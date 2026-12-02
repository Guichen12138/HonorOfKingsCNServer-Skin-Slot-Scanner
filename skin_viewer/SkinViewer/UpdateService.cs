using System.Diagnostics;
using System.IO.Compression;
using System.Net;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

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
        var handler = new SocketsHttpHandler
        {
            UseProxy = true,
            AutomaticDecompression = DecompressionMethods.All,
            ConnectTimeout = TimeSpan.FromSeconds(6),
            PooledConnectionLifetime = TimeSpan.FromMinutes(3),
        };
        var client = new HttpClient(handler)
        {
            Timeout = TimeSpan.FromSeconds(30),
        };
        client.DefaultRequestHeaders.UserAgent.ParseAdd("Mozilla/5.0 HonorOfKingsSkinViewer/" + AppConfig.CurrentVersion);
        return client;
    }

    public static string Sha256Hex(byte[] data)
    {
        byte[] hash = SHA256.HashData(data);
        return Convert.ToHexString(hash);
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
        string? latestSha = await TryResolveLatestBranchShaAsync(ct);
        string refOrSha = !string.IsNullOrEmpty(latestSha) ? latestSha : AppConfig.RepoBranch;
        long buster = DateTimeOffset.UtcNow.ToUnixTimeSeconds();

        var sources = new List<(string Name, string Url)>();

        if (!string.IsNullOrEmpty(latestSha))
        {
            // 精确到 commit SHA 的 jsDelivr 地址：永不命中旧分支缓存，且国内直连快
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

        sources.Add((
            "jsDelivr 分支源",
            $"https://cdn.jsdelivr.net/gh/{AppConfig.RepoOwner}/{AppConfig.RepoName}@{AppConfig.RepoBranch}/{AppConfig.ExcelFileName}"));

        var candidates = sources
            .Select<(string Name, string Url), (string Label, Func<CancellationToken, Task<ExcelRemoteCheckResult>> Factory)>(src =>
            (
                src.Name,
                async token =>
                {
                    using var req = new HttpRequestMessage(HttpMethod.Get, src.Url);
                    req.Headers.CacheControl = new System.Net.Http.Headers.CacheControlHeaderValue { NoCache = true };

                    using var resp = await Http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, token);
                    if (!resp.IsSuccessStatusCode)
                    {
                        throw new HttpRequestException($"HTTP {(int)resp.StatusCode}");
                    }

                    byte[] bytes = await resp.Content.ReadAsByteArrayAsync(token);
                    if (!XlsxParser.IsValidXlsx(bytes))
                    {
                        throw new InvalidDataException("返回内容不是有效的 xlsx 文件");
                    }

                    // SHA256 短路：若与本地文件完全一致，直接复用已解析的本地快照，省掉重复 XML 解析与全表 Diff
                    if (localHash is not null
                        && localSnapshot is not null
                        && string.Equals(localHash, Sha256Hex(bytes), StringComparison.Ordinal))
                    {
                        return new ExcelRemoteCheckResult(bytes, src.Name, latestSha, localSnapshot, IsIdenticalToLocal: true);
                    }

                    var snapshot = XlsxParser.Parse(bytes);
                    return new ExcelRemoteCheckResult(bytes, src.Name, latestSha, snapshot, IsIdenticalToLocal: false);
                }
            ))
            .ToList();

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
            string text = await Http.GetStringAsync(url, cts.Token);
            var m = Regex.Match(text, @"([0-9a-f]{40})\s+refs/heads/" + Regex.Escape(AppConfig.RepoBranch));
            if (m.Success) return m.Groups[1].Value;
            throw new InvalidDataException("未匹配到分支 HEAD SHA");
        }

        async Task<string> FetchApiCommitShaAsync(CancellationToken token)
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(token);
            cts.CancelAfter(TimeSpan.FromSeconds(5));
            string json = await Http.GetStringAsync(apiCommits, cts.Token);
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.TryGetProperty("sha", out var shaProp)
                && shaProp.GetString() is { Length: 40 } sha)
            {
                return sha;
            }
            throw new InvalidDataException("API 未返回有效 SHA");
        }

        var candidates = new List<(string Label, Func<CancellationToken, Task<string>> Factory)>
        {
            ("gh-proxy info/refs", token => FetchInfoRefsAsync("https://gh-proxy.com/" + infoRefsPath, token)),
            ("github info/refs", token => FetchInfoRefsAsync(infoRefsPath, token)),
            ("github commits api", FetchApiCommitShaAsync),
        };

        try
        {
            // 主线路发出后若 250ms 未返回，自动并发拉起备选线路，谁最快返回就用谁并立即取消慢线路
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
            var (label, factory) = candidates[nextIdx++];
            Task<T> task = factory(winnerCts.Token);
            _ = task.ContinueWith(static t => _ = t.Exception, TaskContinuationOptions.OnlyOnFaulted);
            running[task] = label;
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
            currentVer = new Version(1, 0, 0);
        }

        // 优先走官方 Releases API
        var fromApi = await TryCheckViewerViaApiAsync(currentVer, ct);
        if (fromApi is not null)
        {
            return fromApi;
        }

        // 兜底：若公共网络环境命中 GitHub API 60 次/小时匿名限流，通过镜像读取 releases.atom + expanded_assets
        return await TryCheckViewerViaAtomAsync(currentVer, ct);
    }

    private static async Task<ViewerUpdateInfo?> TryCheckViewerViaApiAsync(Version currentVer, CancellationToken ct)
    {
        string apiUrl = $"https://api.github.com/repos/{AppConfig.RepoOwner}/{AppConfig.RepoName}/releases?per_page=30";
        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(6));
            string json = await Http.GetStringAsync(apiUrl, cts.Token);
            if (string.IsNullOrWhiteSpace(json)) return null;

            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.ValueKind != JsonValueKind.Array) return null;

            Version? bestVer = null;
            ViewerUpdateInfo? bestInfo = null;

            foreach (var rel in doc.RootElement.EnumerateArray())
            {
                if (rel.TryGetProperty("draft", out var d) && d.GetBoolean()) continue;

                string notes = rel.TryGetProperty("body", out var b) ? (b.GetString() ?? "") : "";
                if (!rel.TryGetProperty("assets", out var assets) || assets.ValueKind != JsonValueKind.Array)
                    continue;

                foreach (var asset in assets.EnumerateArray())
                {
                    string name = asset.TryGetProperty("name", out var n) ? (n.GetString() ?? "") : "";
                    string dlUrl = asset.TryGetProperty("browser_download_url", out var u) ? (u.GetString() ?? "") : "";
                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(dlUrl)) continue;

                    // GitHub 为每个附件提供 "sha256:<hex>" 摘要，用于下载后校验完整性
                    string? sha = null;
                    if (asset.TryGetProperty("digest", out var dg) && dg.ValueKind == JsonValueKind.String)
                    {
                        sha = ParseSha256Digest(dg.GetString());
                    }

                    TryMatchNewerViewerAsset(name, dlUrl, notes, sha, currentVer, ref bestVer, ref bestInfo);
                }
            }

            return bestInfo;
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
                string atom = await Http.GetStringAsync(repoBase + "/releases.atom", cts.Token);
                var tagMatches = Regex.Matches(atom, @"/releases/tag/([^""<\s]+)");
                var tags = tagMatches.Select(m => Uri.UnescapeDataString(m.Groups[1].Value)).Distinct().Take(3).ToList();
                if (tags.Count == 0) continue;

                Version? bestVer = null;
                ViewerUpdateInfo? bestInfo = null;

                foreach (string tag in tags)
                {
                    using var ctsAssets = CancellationTokenSource.CreateLinkedTokenSource(ct);
                    ctsAssets.CancelAfter(TimeSpan.FromSeconds(5));
                    string html = await Http.GetStringAsync(repoBase + "/releases/expanded_assets/" + Uri.EscapeDataString(tag), ctsAssets.Token);
                    foreach (Match m in ExpandedAssetHrefRegex.Matches(html))
                    {
                        string relPath = m.Groups[1].Value;
                        string assetName = Uri.UnescapeDataString(m.Groups[2].Value);
                        string fullUrl = "https://github.com" + relPath;
                        // 此兜底线路拿不到官方摘要：Sha256 置空，下载时将只允许走 GitHub 官方地址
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
        if (!digest.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return null;
        string hex = digest[prefix.Length..].Trim();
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
        // 不把首次安装器 Setup.exe 当成原地自更新包
        if (assetName.Contains("Setup", StringComparison.OrdinalIgnoreCase)
            || assetName.Contains("安装", StringComparison.OrdinalIgnoreCase))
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

    /// <summary>
    /// 下载更新包并校验完整性：
    /// - 拿到 GitHub 官方 SHA256 摘要时，先走国内镜像加速、再走官方地址，任一线路内容与摘要不一致即丢弃；
    /// - 拿不到摘要时（如 API 限流走了兜底线路），只允许从 GitHub 官方地址下载，绝不使用第三方镜像。
    /// </summary>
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
                using var resp = await Http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, ct);
                resp.EnsureSuccessStatusCode();

                long total = resp.Content.Headers.ContentLength ?? -1L;
                await using var netStream = await resp.Content.ReadAsStreamAsync(ct);
                using var ms = new MemoryStream();
                byte[] buf = new byte[65536];
                long readTotal = 0;
                int read;
                while ((read = await netStream.ReadAsync(buf, ct)) > 0)
                {
                    ms.Write(buf, 0, read);
                    readTotal += read;
                    if (total > 0)
                    {
                        progress?.Report((int)Math.Clamp(readTotal * 100L / total, 0, 98));
                    }
                }
                byte[] data = ms.ToArray();
                if (data.Length < 100 * 1024)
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
        string currentExe = Environment.ProcessPath ?? Path.Combine(installDir, AppConfig.ExeFileName);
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

            await using (var es = exeEntry.Open())
            await using (var fs = new FileStream(newExePath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                await es.CopyToAsync(fs, ct);
            }

            // 若更新包内附带了新版 Uninstall.exe，顺带静默更新
            var uninstEntry = zip.Entries.FirstOrDefault(e =>
                string.Equals(e.Name, AppConfig.UninstallFileName, StringComparison.OrdinalIgnoreCase));
            if (uninstEntry is not null)
            {
                string dstUninst = Path.Combine(installDir, AppConfig.UninstallFileName);
                string tmpUninst = dstUninst + ".new";
                try
                {
                    await using (var ues = uninstEntry.Open())
                    await using (var ufs = new FileStream(tmpUninst, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        await ues.CopyToAsync(ufs, ct);
                    }
                    File.Move(tmpUninst, dstUninst, overwrite: true);
                }
                catch
                {
                    try { if (File.Exists(tmpUninst)) File.Delete(tmpUninst); } catch { }
                }
            }
        }
        else
        {
            await File.WriteAllBytesAsync(newExePath, payload, ct);
        }

        // 校验 PE MZ 头
        byte[] head = new byte[2];
        await using (var checkFs = File.OpenRead(newExePath))
        {
            if (await checkFs.ReadAsync(head, ct) < 2 || head[0] != (byte)'M' || head[1] != (byte)'Z')
            {
                try { File.Delete(newExePath); } catch { }
                throw new InvalidDataException("下载的更新文件不是有效的 Windows 可执行程序。");
            }
        }

        progress?.Report(100);

        // Windows 允许对正在运行的 exe 改名为 .old，再把 .new 移入原路径并重启
        try
        {
            if (File.Exists(oldExePath)) File.Delete(oldExePath);
            File.Move(currentExe, oldExePath);
            File.Move(newExePath, currentExe);

            if (restartAfterUpdate)
            {
                var psi = new ProcessStartInfo
                {
                    FileName = currentExe,
                    WorkingDirectory = installDir,
                    UseShellExecute = false,
                };
                psi.ArgumentList.Add("--upgraded");
                Process.Start(psi);
            }
        }
        catch
        {
            if (restartAfterUpdate)
            {
                // 兜底：若被安全软件短暂占用导致改名受阻，等当前进程退出后替换并重拉起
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
