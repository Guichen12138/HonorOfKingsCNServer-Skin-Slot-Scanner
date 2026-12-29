using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;

namespace SkinViewer;

internal sealed record SkinRecord(
    int HeroId,
    string HeroName,
    int SkinId,
    string SkinName,
    string LastModified,
    string SkinQuality = "");

internal sealed class SheetSnapshot
{
    public int HeroCount { get; init; }
    public int SkinCount { get; init; }
    public Dictionary<(int HeroId, int SkinId), SkinRecord> Skins { get; init; } = new();
    public Dictionary<int, string> HeroNames { get; init; } = new();
    public SkinRecord? LatestSkin { get; init; }
}

internal sealed class SheetDiff
{
    public List<SkinRecord> Added { get; } = new();
    public List<(SkinRecord OldRec, SkinRecord NewRec)> Named { get; } = new();
    public List<(SkinRecord OldRec, SkinRecord NewRec)> Renamed { get; } = new();
    public List<(SkinRecord OldRec, SkinRecord NewRec)> QualityAdded { get; } = new();
    public List<(SkinRecord OldRec, SkinRecord NewRec)> QualityChanged { get; } = new();
    public List<(SkinRecord OldRec, SkinRecord NewRec)> TimeUpdated { get; } = new();
    public List<SkinRecord> Removed { get; } = new();
    public List<(int HeroId, string OldName, string NewName)> HeroNamed { get; } = new();

    public int TotalChangeCount =>
        Added.Count + Named.Count + Renamed.Count + QualityAdded.Count + QualityChanged.Count
        + TimeUpdated.Count + Removed.Count + HeroNamed.Count;

    public bool HasAnyChange => TotalChangeCount > 0;
}

internal static class XlsxParser
{
    private static readonly XmlReaderSettings XmlSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        MaxCharactersInDocument = 64L * 1024 * 1024,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
        CloseInput = false,
    };

    public static bool IsValidXlsx(byte[] data)
    {
        if (data is null || data.Length < 1024) return false;
        if (data[0] != (byte)'P' || data[1] != (byte)'K') return false;

        try
        {
            using var z = new ZipArchive(new MemoryStream(data), ZipArchiveMode.Read);
            bool hasWorkbook = z.GetEntry("xl/workbook.xml") is not null
                || z.Entries.Any(e => string.Equals(e.FullName.TrimStart('/'), "xl/workbook.xml", StringComparison.OrdinalIgnoreCase));
            bool hasSheet = z.GetEntry("xl/worksheets/sheet1.xml") is not null
                || z.Entries.Any(e => e.FullName.TrimStart('/').StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase)
                                   && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));
            return hasWorkbook && hasSheet;
        }
        catch
        {
            return false;
        }
    }

    public static SheetSnapshot Parse(string path) => Parse(File.ReadAllBytes(path));

    public static SheetSnapshot Parse(byte[] xlsxBytes)
    {
        using var zip = new ZipArchive(new MemoryStream(xlsxBytes), ZipArchiveMode.Read);

        // 1) 单向流式读取可选的 sharedStrings.xml（零 DOM 树分配）
        var sharedStrings = new List<string>();
        var ssEntry = zip.GetEntry("xl/sharedStrings.xml")
            ?? zip.Entries.FirstOrDefault(e => string.Equals(e.FullName.TrimStart('/'), "xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase));
        if (ssEntry is not null)
        {
            using var ssStream = ssEntry.Open();
            ParseSharedStringsStreaming(ssStream, sharedStrings);
        }

        // 2) 单向流式读取第一个工作表 XML
        var sheetEntry = zip.GetEntry("xl/worksheets/sheet1.xml")
            ?? zip.Entries.FirstOrDefault(e => e.FullName.TrimStart('/').StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase)
                                            && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidDataException("Excel 内未找到工作表 XML。");

        using var sheetStream = sheetEntry.Open();
        using var reader = XmlReader.Create(sheetStream, XmlSettings);

        var skinNameCols = new Dictionary<int, int>();
        var skinQualCols = new Dictionary<int, int>();
        var lmCols = new Dictionary<int, int>();
        int[] sortedSkinIds = Array.Empty<int>();
        var skins = new Dictionary<(int, int), SkinRecord>(1024);
        var heroNames = new Dictionary<int, string>(160);
        var rowCells = new Dictionary<int, (string Value, bool IsNumericCell)>(64);

        int heroCount = 0;
        SkinRecord? latest = null;
        bool headerParsed = false;

        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "row")
                continue;

            rowCells.Clear();
            ReadRowCellsStreaming(reader, sharedStrings, rowCells);
            if (rowCells.Count == 0) continue;

            if (!headerParsed)
            {
                headerParsed = true;
                foreach (var kv in rowCells)
                {
                    int colIdx = kv.Key;
                    string h = kv.Value.Value.Trim();
                    int dash = h.IndexOf('-');
                    if (dash <= 0) continue;

                    if (h.EndsWith("-皮肤名", StringComparison.Ordinal))
                    {
                        if (int.TryParse(h.Substring(0, dash), NumberStyles.Integer, CultureInfo.InvariantCulture, out int sid))
                            skinNameCols[sid] = colIdx;
                    }
                    else if (h.EndsWith("-皮肤品质", StringComparison.Ordinal))
                    {
                        if (int.TryParse(h.Substring(0, dash), NumberStyles.Integer, CultureInfo.InvariantCulture, out int sid) && sid > 0)
                            skinQualCols[sid] = colIdx;
                    }
                    else if (h.EndsWith("-Last-Modified", StringComparison.Ordinal))
                    {
                        if (int.TryParse(h.Substring(0, dash), NumberStyles.Integer, CultureInfo.InvariantCulture, out int sid))
                            lmCols[sid] = colIdx;
                    }
                }
                if (!lmCols.ContainsKey(0) || !skinNameCols.ContainsKey(0))
                    throw new InvalidDataException("工作表缺少 00 槽的皮肤名或 Last-Modified 表头。");
                sortedSkinIds = lmCols.Keys.OrderBy(k => k).ToArray();
                continue;
            }

            if (!rowCells.TryGetValue(0, out var hidCell) ||
                !int.TryParse(hidCell.Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int heroId))
            {
                continue;
            }

            // 与扫描器口径保持一致：00 原皮槽有 Last-Modified 才算已上线英雄
            if (lmCols.TryGetValue(0, out int firstLmCol))
            {
                if (!rowCells.TryGetValue(firstLmCol, out var firstLm) || string.IsNullOrWhiteSpace(firstLm.Value))
                {
                    continue;
                }
            }

            string heroName = rowCells.TryGetValue(1, out var hnCell) ? hnCell.Value.Trim() : "";
            if (heroId < 1 || heroId > 999 || heroNames.ContainsKey(heroId))
                throw new InvalidDataException($"英雄编号异常或重复：{heroId}。");
            heroCount++;
            string resolvedHeroName = string.IsNullOrEmpty(heroName) ? $"{heroId:D3}" : heroName;
            heroNames[heroId] = resolvedHeroName;

            for (int i = 0; i < sortedSkinIds.Length; i++)
            {
                int sid = sortedSkinIds[i];
                int lmCol = lmCols[sid];
                if (!rowCells.TryGetValue(lmCol, out var lmCell) || string.IsNullOrWhiteSpace(lmCell.Value))
                    continue;

                string lm = NormalizeLastModified(lmCell);
                string sname = "";
                if (skinNameCols.TryGetValue(sid, out int snCol) && rowCells.TryGetValue(snCol, out var snCell))
                {
                    sname = snCell.Value.Trim();
                }

                string squal = "";
                if (sid > 0 && skinQualCols.TryGetValue(sid, out int sqCol) && rowCells.TryGetValue(sqCol, out var sqCell))
                {
                    squal = sqCell.Value.Trim();
                }

                var rec = new SkinRecord(heroId, resolvedHeroName, sid, sname, lm, squal);
                skins[(heroId, sid)] = rec;

                if (latest is null || string.CompareOrdinal(rec.LastModified, latest.LastModified) > 0)
                {
                    latest = rec;
                }
            }
        }

        if (heroCount == 0)
            throw new InvalidDataException("工作表没有包含有效 00 槽的英雄数据。");

        return new SheetSnapshot
        {
            HeroCount = heroCount,
            SkinCount = skins.Count,
            Skins = skins,
            HeroNames = heroNames,
            LatestSkin = latest,
        };
    }

    public static SheetDiff Compare(SheetSnapshot local, SheetSnapshot remote)
    {
        var diff = new SheetDiff();

        foreach (var kv in remote.HeroNames.OrderBy(kv => kv.Key))
        {
            int hid = kv.Key;
            string rHeroName = kv.Value;
            if (local.HeroNames.TryGetValue(hid, out string? lHeroName)
                && lHeroName is not null
                && !string.Equals(lHeroName, rHeroName, StringComparison.Ordinal))
            {
                diff.HeroNamed.Add((hid, lHeroName, rHeroName));
            }
        }

        var allKeys = local.Skins.Keys.Union(remote.Skins.Keys)
            .OrderBy(k => k.HeroId)
            .ThenBy(k => k.SkinId);

        foreach (var key in allKeys)
        {
            bool inLocal = local.Skins.TryGetValue(key, out var l);
            bool inRemote = remote.Skins.TryGetValue(key, out var r);

            if (!inLocal && inRemote && r is not null)
            {
                diff.Added.Add(r);
            }
            else if (inLocal && !inRemote && l is not null)
            {
                diff.Removed.Add(l);
            }
            else if (inLocal && inRemote && l is not null && r is not null)
            {
                bool newlyNamed = false;
                if (string.IsNullOrEmpty(l.SkinName) && !string.IsNullOrEmpty(r.SkinName))
                {
                    diff.Named.Add((l, r));
                    newlyNamed = true;
                }
                else if (!string.Equals(l.SkinName, r.SkinName, StringComparison.Ordinal))
                {
                    diff.Renamed.Add((l, r));
                }

                if (!newlyNamed && !string.Equals(l.SkinQuality, r.SkinQuality, StringComparison.Ordinal))
                {
                    if (string.IsNullOrEmpty(l.SkinQuality) && !string.IsNullOrEmpty(r.SkinQuality))
                    {
                        diff.QualityAdded.Add((l, r));
                    }
                    else
                    {
                        diff.QualityChanged.Add((l, r));
                    }
                }

                if (!string.Equals(l.LastModified, r.LastModified, StringComparison.Ordinal))
                {
                    diff.TimeUpdated.Add((l, r));
                }
            }
        }

        return diff;
    }

    private static void ParseSharedStringsStreaming(Stream ssStream, List<string> sharedStrings)
    {
        using var reader = XmlReader.Create(ssStream, XmlSettings);
        var sb = new StringBuilder(64);

        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "si")
                continue;

            if (reader.IsEmptyElement)
            {
                sharedStrings.Add(string.Empty);
                continue;
            }

            sb.Clear();
            ReadRichTextContainer(reader, "si", sb);
            sharedStrings.Add(sb.ToString());
        }
    }

    private static void ReadRichTextContainer(XmlReader reader, string containerLocalName, StringBuilder sb)
    {
        bool moved = reader.Read();
        while (moved)
        {
            if (reader.NodeType == XmlNodeType.Element)
            {
                if (reader.LocalName == "rPh")
                {
                    if (!reader.IsEmptyElement)
                    {
                        reader.Skip();
                        continue;
                    }
                }
                else if (reader.LocalName == "t" && !reader.IsEmptyElement)
                {
                    sb.Append(reader.ReadElementContentAsString());
                    continue;
                }
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == containerLocalName)
            {
                return;
            }

            moved = reader.Read();
        }
    }

    private static void ReadRowCellsStreaming(
        XmlReader reader,
        List<string> sharedStrings,
        Dictionary<int, (string Value, bool IsNumericCell)> cells)
    {
        if (reader.IsEmptyElement) return;

        int nextCol = 0;
        var inlineSb = new StringBuilder(32);

        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
                return;

            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "c")
                continue;

            string? cellRef = reader.GetAttribute("r");
            string? cellType = reader.GetAttribute("t");
            int colIdx = cellRef is not null ? ParseColumnIndex(cellRef) : nextCol;
            nextCol = colIdx + 1;

            if (reader.IsEmptyElement)
                continue;

            string value = "";
            bool isNumeric = false;

            bool innerMoved = reader.Read();
            while (innerMoved)
            {
                if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "c")
                    break;

                if (reader.NodeType == XmlNodeType.Element)
                {
                    if (cellType == "inlineStr" && reader.LocalName == "is")
                    {
                        if (!reader.IsEmptyElement)
                        {
                            inlineSb.Clear();
                            ReadRichTextContainer(reader, "is", inlineSb);
                            value = inlineSb.ToString();
                        }
                    }
                    else if (reader.LocalName == "v" && !reader.IsEmptyElement)
                    {
                        string rawVal = reader.ReadElementContentAsString();
                        if (cellType == "s")
                        {
                            if (int.TryParse(rawVal, NumberStyles.Integer, CultureInfo.InvariantCulture, out int idx)
                                && (uint)idx < (uint)sharedStrings.Count)
                            {
                                value = sharedStrings[idx];
                            }
                        }
                        else if (cellType == "str")
                        {
                            value = rawVal;
                        }
                        else
                        {
                            value = rawVal;
                            isNumeric = string.IsNullOrEmpty(cellType) || cellType == "n";
                        }
                        continue;
                    }
                }

                innerMoved = reader.Read();
            }

            if (!string.IsNullOrEmpty(value))
            {
                cells[colIdx] = (value, isNumeric);
            }
        }
    }

    private static readonly string[] AcceptedLastModifiedFormats =
    {
        "yyyy-MM-dd HH:mm:ss",
        "yyyy/MM/dd HH:mm:ss",
        "yyyy-M-d H:mm:ss",
        "yyyy/M/d H:mm:ss",
        "yyyy-MM-dd HH:mm",
        "yyyy/MM/dd HH:mm",
        "yyyy-M-d H:mm",
        "yyyy/M/d H:mm",
    };

    private static string NormalizeLastModified((string Value, bool IsNumericCell) cell)
    {
        string raw = cell.Value.Trim();
        if (cell.IsNumericCell
            && double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double oaDate)
            && oaDate is > 35000.0 and < 80000.0)
        {
            try
            {
                return DateTime.FromOADate(oaDate).ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }
            catch { }
        }
        if (DateTime.TryParseExact(raw, AcceptedLastModifiedFormats, CultureInfo.InvariantCulture,
                                   DateTimeStyles.None, out DateTime parsed))
            return parsed.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        throw new InvalidDataException("表格含无法识别的 Last-Modified 时间。");
    }

    private static int ParseColumnIndex(string cellRef)
    {
        int col = 0;
        foreach (char ch in cellRef)
        {
            if (ch >= 'A' && ch <= 'Z')
            {
                col = col * 26 + (ch - 'A' + 1);
            }
            else if (ch >= 'a' && ch <= 'z')
            {
                col = col * 26 + (ch - 'a' + 1);
            }
            else
            {
                break;
            }
        }
        return Math.Max(0, col - 1);
    }
}
