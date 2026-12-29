using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace SkinViewer;

internal sealed record ExcelRemoteCheckResult(
    byte[] RemoteBytes,
    string SourceName,
    string? CommitSha,
    SheetSnapshot RemoteSheet,
    bool IsIdenticalToLocal = false);

internal sealed record ViewerUpdateInfo(
    string Version,
    string DownloadUrl,
    string AssetName,
    string ReleaseNotes,
    string? Sha256);

internal static class UpdateService
{
    private static readonly HttpClient Http = CreateHttpClient();

    private static HttpClient CreateHttpClient()
    {
        var handler = new HttpClientHandler
        {
            UseProxy = true,
            AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate,
            AllowAutoRedirect = true,
        };
        var client = new HttpClient(handler)
        {
            Timeout = TimeSpan.FromSeconds(30),
        };
        client.DefaultRequestHeaders.UserAgent.ParseAdd("Mozilla/5.0 HonorOfKingsSkinViewer/" + AppConfig.CurrentVersion);
        return client;
    }

    public static string Sha256Hex(byte[] data) => Compat.Sha256Hex(data);

    private static async Task<byte[]> GetBytesWithCancelAsync(
        string url, bool noCache, CancellationToken ct, IProgress<int>? progress = null, TimeSpan? bodyTimeout = null)
    {
        // ResponseHeadersRead 只将 HttpClient.Timeout 覆盖到响应头，正文读取也要有期限。
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(ct);
        deadline.CancelAfter(bodyTimeout ?? Http.Timeout);
        ct = deadline.Token;
        using var req = new HttpRequestMessage(HttpMethod.Get, url);
        if (noCache)
        {
            req.Headers.CacheControl = new System.Net.Http.Headers.CacheControlHeaderValue { NoCache = true };
        }

        using var resp = await Http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
        if (!resp.IsSuccessStatusCode)
        {
            throw new HttpRequestException($"HTTP {(int)resp.StatusCode}");
        }

        const int maxBytes = 32 * 1024 * 1024;
        bool compressed = resp.Content.Headers.ContentEncoding.Count > 0;
        long total = compressed ? -1 : (resp.Content.Headers.ContentLength ?? -1);
        if (total > maxBytes) throw new InvalidDataException("响应超过 32 MiB 限制。");
        using var reg = ct.Register(() => { try { resp.Dispose(); } catch { } });
        using var stream = await resp.Content.ReadAsStreamAsync().ConfigureAwait(false);
        using var ms = new MemoryStream();
        byte[] buf = new byte[32768];
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            int n = await stream.ReadAsync(buf, 0, buf.Length, ct).ConfigureAwait(false);
            if (n <= 0) break;
            if (ms.Length + n > maxBytes) throw new InvalidDataException("响应超过 32 MiB 限制。");
            ms.Write(buf, 0, n);
            if (total > 0) progress?.Report((int)Compat.Clamp(ms.Length * 100 / total, 0L, 98L));
        }
        ct.ThrowIfCancellationRequested();
        if (total >= 0 && ms.Length != total) throw new InvalidDataException("下载内容不完整。");
        return ms.ToArray();
    }

    private static async Task<string> GetStringWithCancelAsync(string url, CancellationToken ct)
    {
        byte[] bytes = await GetBytesWithCancelAsync(url, noCache: false, ct).ConfigureAwait(false);
        return Encoding.UTF8.GetString(bytes);
    }

    // --------------------------------------------------------
    // 1. 拉取仓库最新 hero_skin_scan.xlsx（Happy Eyeballs 多源阶梯竞速 + SHA256 短路）
    // --------------------------------------------------------

    public static async Task<ExcelRemoteCheckResult> FetchLatestExcelAsync(
        byte[]? localBytes = null,
        SheetSnapshot? localSnapshot = null,
        CancellationToken ct = default)
    {
        string? localHash = localBytes is not null ? Sha256Hex(localBytes) : null;
        string? latestSha = await TryResolveLatestBranchShaAsync(ct).ConfigureAwait(false);
        string refOrSha = !string.IsNullOrEmpty(latestSha) ? latestSha! : AppConfig.RepoBranch;
        long buster = DateTimeOffset.UtcNow.ToUnixTimeSeconds();

        var sources = new List<(string Name, string Url)>();

        if (!string.IsNullOrEmpty(latestSha))
        {
            sources.Add((
                "jsDelivr CDN",
                $"https://cdn.jsdelivr.net/gh/{AppConfig.RepoOwner}/{AppConfig.RepoName}@{latestSha}/{AppConfig.ExcelFileName}"));
        }

        sources.Add((
            "GitHub 镜像源 (gh-proxy)",
            $"https://gh-proxy.com/https://raw.githubusercontent.com/{AppConfig.RepoOwner}/{AppConfig.RepoName}/{refOrSha}/{AppConfig.ExcelFileName}?t={buster}"));

        sources.Add((
            "GitHub 官方源",
            $"https://raw.githubusercontent.com/{AppConfig.RepoOwner}/{AppConfig.RepoName}/{refOrSha}/{AppConfig.ExcelFileName}?t={buster}"));

        // 已锁定提交时，分支缓存可能仍指向旧表，不能让它赢得竞速并标为最新提交。
        if (string.IsNullOrEmpty(latestSha))
        {
            sources.Add((
                "jsDelivr 分支源",
                $"https://cdn.jsdelivr.net/gh/{AppConfig.RepoOwner}/{AppConfig.RepoName}@{AppConfig.RepoBranch}/{AppConfig.ExcelFileName}"));
        }

        var candidates = new List<(string Label, Func<CancellationToken, Task<ExcelRemoteCheckResult>> Factory)>();
        foreach (var src in sources)
        {
            string sName = src.Name;
            string sUrl = src.Url;
            candidates.Add((
                sName,
                async token =>
                {
                    byte[] bytes = await GetBytesWithCancelAsync(sUrl, noCache: true, token).ConfigureAwait(false);
                    token.ThrowIfCancellationRequested();
                    if (!XlsxParser.IsValidXlsx(bytes))
                    {
                        throw new InvalidDataException("返回内容不是有效的 xlsx 文件");
                    }

                    if (localHash is not null
                        && localSnapshot is not null
                        && string.Equals(localHash, Sha256Hex(bytes), StringComparison.Ordinal))
                    {
                        return new ExcelRemoteCheckResult(bytes, sName, latestSha, localSnapshot, IsIdenticalToLocal: true);
                    }

                    token.ThrowIfCancellationRequested();
                    var snapshot = XlsxParser.Parse(bytes);
                    return new ExcelRemoteCheckResult(bytes, sName, latestSha, snapshot, IsIdenticalToLocal: false);
                }));
        }

        return await RaceStaggeredAsync(
            candidates,
            staggerDelay: TimeSpan.FromMilliseconds(280),
            failurePrefix: "所有下载线路均未能连上仓库：",
            ct: ct);
    }

    private static async Task<string?> TryResolveLatestBranchShaAsync(CancellationToken ct)
    {
        string infoRefsPath = $"https://github.com/{AppConfig.RepoOwner}/{AppConfig.RepoName}/info/refs?service=git-upload-pack";
        string apiCommits = $"https://api.github.com/repos/{AppConfig.RepoOwner}/{AppConfig.RepoName}/commits/{AppConfig.RepoBranch}";

        async Task<string> FetchInfoRefsAsync(string url, CancellationToken token)
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(token);
            cts.CancelAfter(TimeSpan.FromSeconds(5));
            string text = await GetStringWithCancelAsync(url, cts.Token);
            var m = Regex.Match(text, @"([0-9a-f]{40})\s+refs/heads/" + Regex.Escape(AppConfig.RepoBranch) + @"(?=[\s\0]|$)");
            if (m.Success) return m.Groups[1].Value;
            throw new InvalidDataException("未匹配到分支 HEAD SHA");
        }

        async Task<string> FetchApiCommitShaAsync(CancellationToken token)
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(token);
            cts.CancelAfter(TimeSpan.FromSeconds(5));
            string json = await GetStringWithCancelAsync(apiCommits, cts.Token);
            var ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            if (ser.DeserializeObject(json) is IDictionary<string, object> root
                && root.TryGetValue("sha", out object? shaObj)
                && shaObj is string sha
                && Regex.IsMatch(sha, "^[0-9a-fA-F]{40}$"))
            {
                return sha;
            }
            throw new InvalidDataException("API 未返回有效 SHA");
        }

        var candidates = new List<(string Label, Func<CancellationToken, Task<string>> Factory)>
        {
            ("github info/refs", token => FetchInfoRefsAsync(infoRefsPath, token)),
            ("gh-proxy info/refs", token => FetchInfoRefsAsync("https://gh-proxy.com/" + infoRefsPath, token)),
            ("github commits api", FetchApiCommitShaAsync),
        };

        try
        {
            return await RaceStaggeredAsync(
                candidates,
                staggerDelay: TimeSpan.FromMilliseconds(250),
                failurePrefix: "SHA 解析失败",
                ct: ct);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested)
        {
            throw;
        }
        catch
        {
            return null;
        }
    }

    private static async Task<T> RaceStaggeredAsync<T>(
        IReadOnlyList<(string Label, Func<CancellationToken, Task<T>> Factory)> candidates,
        TimeSpan staggerDelay,
        string failurePrefix,
        CancellationToken ct)
    {
        using var winnerCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
        var running = new Dictionary<Task<T>, string>();
        var errors = new List<string>();
        int nextIdx = 0;

        void LaunchNext()
        {
            var item = candidates[nextIdx++];
            Task<T> task = item.Factory(winnerCts.Token);
            _ = task.ContinueWith(static t => _ = t.Exception, TaskContinuationOptions.OnlyOnFaulted);
            running[task] = item.Label;
        }

        while (nextIdx < candidates.Count || running.Count > 0)
        {
            ct.ThrowIfCancellationRequested();

            if (running.Count == 0 && nextIdx < candidates.Count)
            {
                LaunchNext();
            }

            Task finished;
            if (nextIdx < candidates.Count)
            {
                using var delayCts = CancellationTokenSource.CreateLinkedTokenSource(winnerCts.Token);
                Task delayTask = Task.Delay(staggerDelay, delayCts.Token);
                var waitSet = new List<Task>(running.Count + 1);
                waitSet.AddRange(running.Keys);
                waitSet.Add(delayTask);

                finished = await Task.WhenAny(waitSet);
                if (finished == delayTask)
                {
                    ct.ThrowIfCancellationRequested();
                    LaunchNext();
                    continue;
                }
                delayCts.Cancel();
            }
            else
            {
                finished = await Task.WhenAny(running.Keys);
            }

            var doneTask = (Task<T>)finished;
            string srcLabel = running[doneTask];
            running.Remove(doneTask);

            if (doneTask.Status == TaskStatus.RanToCompletion)
            {
                T result = await doneTask;
                winnerCts.Cancel();
                return result;
            }

            ct.ThrowIfCancellationRequested();
            string msg = doneTask.Exception?.GetBaseException().Message ?? "请求取消或超时";
            errors.Add($"{srcLabel}: {msg}");
        }

        throw new InvalidOperationException(failurePrefix + "\n" + string.Join("\n", errors));
    }

    // --------------------------------------------------------
    // 2. 检查并自更新查看器程序（读取 GitHub Releases 中发布的 SkinViewer_vX.Y.Z.zip/.exe）
    // --------------------------------------------------------

    private static readonly Regex ViewerAssetRegex = new(
        @"(?:SkinViewer|王者荣耀皮肤格子查看器)[_-]?v?(\d+\.\d+\.\d+)\.(zip|exe)$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex ExpandedAssetHrefRegex = new(
        @"href=""(/[^""]+/releases/download/[^""]+/([^""/]+))""",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public static async Task<ViewerUpdateInfo?> CheckViewerUpdateAsync(CancellationToken ct = default)
    {
        if (!Version.TryParse(AppConfig.CurrentVersion, out var currentVer))
        {
            currentVer = new Version(1, 1, 0);
        }

        // API 成功且未发现更新时无需重复拉取 Atom 和多个版本的附件列表。
        var (success, update) = await TryCheckViewerViaApiAsync(currentVer, ct).ConfigureAwait(false);
        if (success) return update;
        return await TryCheckViewerViaAtomAsync(currentVer, ct).ConfigureAwait(false);
    }

    private static async Task<(bool Success, ViewerUpdateInfo? Update)> TryCheckViewerViaApiAsync(Version currentVer, CancellationToken ct)
    {
        string apiUrl = $"https://api.github.com/repos/{AppConfig.RepoOwner}/{AppConfig.RepoName}/releases?per_page=30";
        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(6));
            string json = await GetStringWithCancelAsync(apiUrl, cts.Token);
            if (string.IsNullOrWhiteSpace(json)) return (false, null);

            var ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            if (ser.DeserializeObject(json) is not object[] relList) return (false, null);

            Version? bestVer = null;
            ViewerUpdateInfo? bestInfo = null;

            foreach (object? relObj in relList)
            {
                if (relObj is not IDictionary<string, object> rel) continue;
                if (rel.TryGetValue("draft", out object? dObj) && dObj is bool isDraft && isDraft) continue;

                string notes = rel.TryGetValue("body", out object? bObj) && bObj is string bs ? bs : "";
                if (!rel.TryGetValue("assets", out object? assetsObj) || assetsObj is not IEnumerable assets)
                    continue;

                foreach (object? assetObj in assets)
                {
                    if (assetObj is not IDictionary<string, object> asset) continue;
                    string name = asset.TryGetValue("name", out object? nObj) && nObj is string ns ? ns : "";
                    string dlUrl = asset.TryGetValue("browser_download_url", out object? uObj) && uObj is string us ? us : "";
                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(dlUrl)) continue;

                    string? sha = null;
                    if (asset.TryGetValue("digest", out object? dgObj) && dgObj is string dgStr)
                    {
                        sha = ParseSha256Digest(dgStr);
                    }

                    TryMatchNewerViewerAsset(name, dlUrl, notes, sha, currentVer, ref bestVer, ref bestInfo);
                }
            }

            return (true, bestInfo);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested)
        {
            throw;
        }
        catch
        {
            return (false, null);
        }
    }

    private static async Task<ViewerUpdateInfo?> TryCheckViewerViaAtomAsync(Version currentVer, CancellationToken ct)
    {
        string[] bases =
        {
            $"https://gh-proxy.com/https://github.com/{AppConfig.RepoOwner}/{AppConfig.RepoName}",
            $"https://github.com/{AppConfig.RepoOwner}/{AppConfig.RepoName}",
        };

        foreach (string repoBase in bases)
        {
            ct.ThrowIfCancellationRequested();
            try
            {
                using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
                cts.CancelAfter(TimeSpan.FromSeconds(6));
                string atom = await GetStringWithCancelAsync(repoBase + "/releases.atom", cts.Token);
                var tagMatches = Regex.Matches(atom, @"/releases/tag/([^""<\s]+)");
                var tags = tagMatches.Cast<Match>()
                    .Select(m => Uri.UnescapeDataString(m.Groups[1].Value))
                    .Distinct()
                    .Take(5)
                    .ToList();
                if (tags.Count == 0) continue;

                Version? bestVer = null;
                ViewerUpdateInfo? bestInfo = null;

                foreach (string tag in tags)
                {
                    using var ctsAssets = CancellationTokenSource.CreateLinkedTokenSource(ct);
                    ctsAssets.CancelAfter(TimeSpan.FromSeconds(5));
                    string html = await GetStringWithCancelAsync(repoBase + "/releases/expanded_assets/" + Uri.EscapeDataString(tag), ctsAssets.Token);
                    foreach (Match m in ExpandedAssetHrefRegex.Matches(html))
                    {
                        string relPath = m.Groups[1].Value;
                        string assetName = Uri.UnescapeDataString(m.Groups[2].Value);
                        string fullUrl = "https://github.com" + relPath;
                        TryMatchNewerViewerAsset(assetName, fullUrl, "", null, currentVer, ref bestVer, ref bestInfo);
                    }
                }

                return bestInfo;
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested)
            {
                throw;
            }
            catch { }
        }

        return null;
    }

    private static string? ParseSha256Digest(string? digest)
    {
        if (string.IsNullOrWhiteSpace(digest)) return null;
        const string prefix = "sha256:";
        if (!digest!.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return null;
        string hex = digest.Substring(prefix.Length).Trim();
        return Regex.IsMatch(hex, "^[0-9a-fA-F]{64}$") ? hex.ToLowerInvariant() : null;
    }

    private static bool TryMatchNewerViewerAsset(
        string assetName,
        string downloadUrl,
        string notes,
        string? sha256,
        Version currentVer,
        ref Version? bestVer,
        ref ViewerUpdateInfo? bestInfo)
    {
        if (assetName.ContainsIgnoreCase("Setup") || assetName.ContainsIgnoreCase("安装"))
        {
            return false;
        }

        var m = ViewerAssetRegex.Match(assetName);
        if (!m.Success) return false;

        if (Version.TryParse(m.Groups[1].Value, out var ver) && ver > currentVer)
        {
            if (bestVer is null || ver > bestVer)
            {
                bestVer = ver;
                bestInfo = new ViewerUpdateInfo(m.Groups[1].Value, downloadUrl, assetName, notes.Trim(), sha256);
                return true;
            }
        }
        return false;
    }

    public static async Task ApplyViewerSelfUpdateAsync(
        ViewerUpdateInfo info,
        string installDir,
        IProgress<int>? progress = null,
        CancellationToken ct = default)
    {
        byte[] payload = await DownloadVerifiedPackageAsync(info, progress, ct);
        await ApplyViewerPackageBytesAsync(payload, info.AssetName, installDir, progress, ct);
    }

    public static async Task<byte[]> DownloadVerifiedPackageAsync(
        ViewerUpdateInfo info,
        IProgress<int>? progress = null,
        CancellationToken ct = default)
    {
        bool hasDigest = !string.IsNullOrEmpty(info.Sha256);
        string[] downloadUrls = hasDigest
            ? new[] { "https://gh-proxy.com/" + info.DownloadUrl, info.DownloadUrl }
            : new[] { info.DownloadUrl };

        byte[]? payload = null;
        Exception? lastErr = null;

        foreach (string url in downloadUrls)
        {
            ct.ThrowIfCancellationRequested();
            payload = null;
            try
            {
                byte[] data = await GetBytesWithCancelAsync(url, noCache: false, ct, progress, TimeSpan.FromSeconds(120)).ConfigureAwait(false);
                if (data.Length < 4 * 1024)
                {
                    lastErr = new InvalidDataException("文件不完整");
                    continue;
                }

                if (hasDigest)
                {
                    string actual = Sha256Hex(data);
                    if (!string.Equals(actual, info.Sha256, StringComparison.OrdinalIgnoreCase))
                    {
                        lastErr = new InvalidDataException("SHA256 校验不一致，已丢弃该线路下载的文件");
                        continue;
                    }
                }

                payload = data;
                break;
            }
            catch (Exception ex) when (ex is not OperationCanceledException || !ct.IsCancellationRequested)
            {
                lastErr = ex;
            }
        }

        ct.ThrowIfCancellationRequested();
        if (payload is null)
        {
            throw new InvalidOperationException("下载查看器更新包失败：" + (lastErr?.Message ?? "文件不完整"));
        }

        return payload;
    }

    public static async Task ApplyViewerPackageBytesAsync(
        byte[] payload,
        string assetName,
        string installDir,
        IProgress<int>? progress = null,
        CancellationToken ct = default,
        bool restartAfterUpdate = true)
    {
        string currentExe = Compat.ProcessPath;
        if (string.IsNullOrEmpty(currentExe))
        {
            currentExe = Path.Combine(installDir, AppConfig.ExeFileName);
        }
        string newExePath = currentExe + ".new";
        string oldExePath = currentExe + ".old";

        if (assetName.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
        {
            using var zip = new ZipArchive(new MemoryStream(payload), ZipArchiveMode.Read);
            var exeEntry = zip.Entries.FirstOrDefault(e =>
                    string.Equals(e.Name, AppConfig.ExeFileName, StringComparison.OrdinalIgnoreCase))
                ?? zip.Entries.FirstOrDefault(e =>
                    e.Name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)
                    && !e.Name.Equals(AppConfig.UninstallFileName, StringComparison.OrdinalIgnoreCase))
                ?? throw new InvalidDataException("更新压缩包内未找到查看器可执行文件。");

            using (var es = exeEntry.Open())
            using (var fs = new FileStream(newExePath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                await es.CopyToAsync(fs, 65536, ct);
            }

            var uninstEntry = zip.Entries.FirstOrDefault(e =>
                string.Equals(e.Name, AppConfig.UninstallFileName, StringComparison.OrdinalIgnoreCase));
            if (uninstEntry is not null)
            {
                string dstUninst = Path.Combine(installDir, AppConfig.UninstallFileName);
                string tmpUninst = dstUninst + ".new";
                try
                {
                    using (var ues = uninstEntry.Open())
                    using (var ufs = new FileStream(tmpUninst, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        await ues.CopyToAsync(ufs, 65536, ct);
                    }
                    Compat.MoveOverwrite(tmpUninst, dstUninst);
                }
                catch
                {
                    try { if (File.Exists(tmpUninst)) File.Delete(tmpUninst); } catch { }
                }
            }
        }
        else
        {
            File.WriteAllBytes(newExePath, payload);
        }

        // 校验 PE MZ 头
        byte[] head = new byte[2];
        using (var checkFs = File.OpenRead(newExePath))
        {
            if (await checkFs.ReadAsync(head, 0, 2, ct) < 2 || head[0] != (byte)'M' || head[1] != (byte)'Z')
            {
                try { File.Delete(newExePath); } catch { }
                throw new InvalidDataException("下载的更新文件不是有效的 Windows 可执行程序。");
            }
        }

        progress?.Report(100);

        try
        {
            if (File.Exists(oldExePath)) File.Delete(oldExePath);
            File.Move(currentExe, oldExePath);
            File.Move(newExePath, currentExe);

            if (restartAfterUpdate)
            {
                Process.Start(new ProcessStartInfo
                {
                    FileName = currentExe,
                    Arguments = "--upgraded",
                    WorkingDirectory = installDir,
                    UseShellExecute = false,
                });
            }
        }
        catch
        {
            if (restartAfterUpdate)
            {
                string cmd = $"/c timeout /t 1 /nobreak >nul & move /y \"{newExePath}\" \"{currentExe}\" >nul & start \"\" \"{currentExe}\" --upgraded";
                Process.Start(new ProcessStartInfo
                {
                    FileName = "cmd.exe",
                    Arguments = cmd,
                    WorkingDirectory = installDir,
                    CreateNoWindow = true,
                    UseShellExecute = false,
                });
            }
            else
            {
                throw;
            }
        }
    }
}
