// ============================================================
// hero_scan_cs —— C# 扫描引擎
//
// 被 hero_scan.py 当子进程调用：
//     hero_scan_cs.exe <起始英雄号> <结束英雄号> <并发> <起始槽> <结束槽> [h1|h2] [warm] [range|full]
//
// 每完成一个英雄，往 stdout 吐一行 JSON：
//     {"hero_id":105,"failed":0,"results":[{"skin_id":0,"lm":"2020-04-26 11:44:26"},...]}
//
// results 只包含实际存在（200/206 且有 Last-Modified）的格子；
// failed 是这一英雄重试完仍失败的格子数。failed_slots 列出需单独复核的槽号。
// 00 槽 404 的空号英雄输出 {"hero_id":n,"failed":0,"results":[]}。
//
// 扫描语义和 hero_scan.py 的 requests 版逐条对应：
// 重试 3 次、429 全局冷却、过期 404 带 buster 回源确认、
// Last-Modified 转北京时间。
//
// 优化要点：
// 1. 00 槽命中后，01~19 槽全部并行探测，由全局 SemaphoreSlim 维持满并发，
//    避免单英雄串行把有效并发从 512 压到 139；
// 2. GET 带 Range: bytes=0-0（兼容 206/200，416 自动回退普通 GET），
//    消除 .NET SocketsHttpHandler 默认 1MB MaxResponseDrainSize
//    对 ~980 张 200KB 原画的后台排空流量（~187MB → ~1KB）并保持长连接复用；
// 3. 启用 EnableMultipleHttp2Connections，支持 HTTP/2 多连接并发；
// 4. 零反射 Utf8JsonWriter 输出 JSON，支持单文件裁剪/压缩发布。
// ============================================================

using System.Buffers;
using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

internal static class Program
{
    // --------------------------------------------------------
    // 配置（和 hero_scan.py 保持一致）
    // --------------------------------------------------------

    const int RETRIES = 3;          // 单地址失败后的重试次数
    const double RETRY_DELAY = 0.5; // 每次重试前的等待秒数（按次数递增）
    const int TIMEOUT_MS = 10_000;  // 请求超时
    const int THROTTLE_MS = 1_000;  // 429 最小冷却
    const int MAX_COOLDOWN_MS = 30_000;  // 超过本轮等待预算则停止，不能提前重发
    const int PRESSURE_THRESHOLD = 16;
    const int TAIL_STOP_MISSES = 4;    // 连续 4 个槽位 404 即停（覆盖已知 3 槽空洞）
    const int MAX_DYNAMIC_SKIN = 99;   // 30{hero:D3}{skin:D2}.jpg 最大支持 99 槽

    static readonly string BaseUrl = "https://image.smoba.qq.com/Picture/HeroOriginalPainting/";
    static readonly RangeHeaderValue FirstByteRange = new(0, 0);

    // 整轮扫描共用的缓存标记：只在重试时带上，强制回源
    static readonly string CacheBuster =
        DateTimeOffset.UtcNow.ToUnixTimeMilliseconds().ToString();

    static HttpClient Http = null!;
    static SemaphoreSlim Gate = null!;
    static bool UseRange = true;
    static readonly HashSet<int> KnownHeroes = new();
    static readonly Dictionary<int, int> KnownEnds = new();
    static long Http1Responses, Http2Responses;
    static int Forbidden;
    const int ForbiddenLimit = 5;

    // 429 全局冷却：任何任务撞到 429 就推后一个窗口，
    // 所有请求发出前先看一眼（对应 hero_scan.py 的 _note_429/_wait_throttle）
    static long _throttleUntilMs, _cooldownBudgetUsed;
    static volatile bool _stopForLimit;
    static int _limit, _retire, _pressureCount;
    static long _pressureWindowStart;
    static long StatRefused, StatTimeout, StatNetwork, Stat429, StatTransient, StatInvalidTime;

    static readonly object PrintLock = new();
    static readonly object ThrottleLock = new();
    static Stream StdoutStream = null!;
    static long _lastFlushMs;
    static int _unflushedLines;

    // --------------------------------------------------------
    // 请求成分统计（跑完打到 stderr，用于定位瓶颈）
    // --------------------------------------------------------

    static long StatRequests;    // 发出的请求总数
    static long StatOk200;       // 200/206 且带 Last-Modified
    static long StatConfirm404;  // 边缘缓存的 404 → 带 buster 回源确认
    static long StatFinal404;    // 最终判定不存在
    static long StatRetries;     // 429/5xx/无LM/网络抖动的重试
    static long StatFailed;      // 重试完仍失败

    // --------------------------------------------------------
    // 记录类型
    // --------------------------------------------------------

    sealed record SkinResult(int SkinId, string? LastModified, bool Failed, string? ETag = null)
    {
        public bool Exists => LastModified is not null;
    }

    sealed record HeroResult(int HeroId, IReadOnlyList<SkinResult> Results, List<int> FailedSlots, int? TailNext = null)
    {
        public int Failed => FailedSlots.Count;
    }

    static async Task<int> Main(string[] args)
    {
        var posArgs = new List<string>(args.Length);
        foreach (string arg in args)
        {
            if (arg.StartsWith("--known=", StringComparison.OrdinalIgnoreCase))
            {
                ParseKnownHeroes(arg.Substring("--known=".Length));
            }
            else if (arg.StartsWith("--ends=", StringComparison.Ordinal))
            {
                foreach (string pair in arg.Substring(7).Split(','))
                {
                    var parts = pair.Split(':');
                    if (parts.Length == 2 && int.TryParse(parts[0], out int id)
                        && int.TryParse(parts[1], out int endSlot) && endSlot <= MAX_DYNAMIC_SKIN)
                        KnownEnds[id] = endSlot;
                }
            }
            else
            {
                posArgs.Add(arg);
            }
        }

        int start      = posArgs.Count > 0 ? int.Parse(posArgs[0], CultureInfo.InvariantCulture) : 1;
        int end        = posArgs.Count > 1 ? int.Parse(posArgs[1], CultureInfo.InvariantCulture) : 999;
        int threads    = posArgs.Count > 2 ? int.Parse(posArgs[2], CultureInfo.InvariantCulture) : 512;
        int skinStart  = posArgs.Count > 3 ? int.Parse(posArgs[3], CultureInfo.InvariantCulture) : 0;
        int skinEnd    = posArgs.Count > 4 ? int.Parse(posArgs[4], CultureInfo.InvariantCulture) : 19;
        string ver     = posArgs.Count > 5 ? posArgs[5] : "h2";
        bool warm      = posArgs.Count > 6 && posArgs[6] == "warm";
        string rngArg  = posArgs.Count > 7 ? posArgs[7] : "range";

        if (threads < 1) threads = 1;
        UseRange = !string.Equals(rngArg, "full", StringComparison.OrdinalIgnoreCase);

        var version = ver == "h2"
            ? HttpVersion.Version20
            : HttpVersion.Version11;

        _limit = threads;
        Gate = new SemaphoreSlim(threads, threads);
        StdoutStream = Console.OpenStandardOutput();
        _lastFlushMs = Environment.TickCount64;

        // 显式关闭系统代理（UseProxy = false）：
        // image.smoba.qq.com 是国内腾讯 CDN，绕开本机 HTTP 代理端口中转开销，
        // 同时也避免用户开启「全局代理」时把 3600+ 请求误发往海外节点
        Http = new HttpClient(new SocketsHttpHandler
        {
            UseProxy = false,
            MaxConnectionsPerServer = threads,
            EnableMultipleHttp2Connections = true,
            PooledConnectionLifetime = TimeSpan.FromMinutes(5),
            ConnectTimeout = TimeSpan.FromMilliseconds(TIMEOUT_MS),
        })
        {
            Timeout = TimeSpan.FromMilliseconds(TIMEOUT_MS),
            DefaultRequestVersion = version,
            DefaultVersionPolicy = HttpVersionPolicy.RequestVersionOrLower,
        };

        Http.DefaultRequestHeaders.UserAgent.ParseAdd("Mozilla/5.0");
        Http.DefaultRequestHeaders.CacheControl = new CacheControlHeaderValue
        {
            NoCache = true,
        };
        Http.DefaultRequestHeaders.Pragma.ParseAdd("no-cache");

        // 连接预热（第 7 个参数传 warm 启用）
        if (warm)
        {
            var warmTasks = new Task[threads];
            for (int i = 0; i < threads; i++)
            {
                warmTasks[i] = WarmOneAsync();
            }
            try { await Task.WhenAll(warmTasks); } catch { }
            Console.Error.WriteLine("{\"warm\": true}");
        }

        var sw = Stopwatch.StartNew();

        int count = end >= start ? end - start + 1 : 0;
        // LPT（最长处理时间优先）关键路径调度：
        // 仍然 100% 扫描 start~end 全部英雄号，但把活跃英雄密集号段排在第一波派发，
        // 让真实英雄在首个 RTT 内同时命中 00 槽并扇出 01~19 槽，消除队尾并发饥饿
        int[] orderedIds = BuildCriticalPathOrder(start, count);
        var tasks = new Task[count];
        for (int i = 0; i < count; i++)
        {
            int id = orderedIds[i];
            tasks[i] = ScanAndEmitAsync(id, skinStart, Math.Max(skinEnd, KnownEnds.GetValueOrDefault(id)));
        }

        try
        {
            await Task.WhenAll(tasks);
        }
        catch (Exception ex)
        {
            FlushStdout();
            Console.Error.WriteLine("hero task fault: " + ex.Message);
            return 1;
        }

        FlushStdout();
        sw.Stop();

        string ts = DateTimeOffset.UtcNow
            .ToOffset(TimeSpan.FromHours(8))
            .ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);

        // 请求成分汇总（stderr，供瓶颈分析）
        Console.Error.WriteLine(
            $"{{\"ts\": \"{ts}\", \"elapsed_s\": {sw.Elapsed.TotalSeconds.ToString("F2", CultureInfo.InvariantCulture)}, " +
            $"\"requests\": {StatRequests}, \"ok200\": {StatOk200}, " +
            $"\"confirm404\": {StatConfirm404}, \"final404\": {StatFinal404}, " +
            $"\"retries\": {StatRetries}, \"failed\": {StatFailed}, " +
            $"\"requested\": \"{ver}\", \"http1\": {Http1Responses}, \"http2\": {Http2Responses}, \"forbidden\": {Forbidden}, \"threads\": {threads}, \"range\": {(UseRange ? "true" : "false")}, " +
            $"\"refused_stream\": {StatRefused}, \"timeouts\": {StatTimeout}, \"network_errors\": {StatNetwork}, " +
            $"\"http429\": {Stat429}, \"http408_5xx\": {StatTransient}, \"invalid_time\": {StatInvalidTime}, " +
            $"\"final_limit\": {_limit}, \"cooldown_ms\": {_cooldownBudgetUsed}, \"known\": {KnownHeroes.Count}}}");

        return 0;
    }

    static async Task WarmOneAsync()
    {
        try
        {
            using var resp = await Http.GetAsync(
                BaseUrl, HttpCompletionOption.ResponseHeadersRead);
            await resp.Content.LoadIntoBufferAsync(64 * 1024);
        }
        catch { }
    }

    static async Task ScanAndEmitAsync(int heroId, int skinStart, int skinEnd)
    {
        var result = await ScanHeroAsync(heroId, skinStart, skinEnd);
        Emit(result);
    }

    // --------------------------------------------------------
    // 扫描一个英雄：先探测 00 槽，空号直接跳过；
    // 命中后并行探测剩余槽位，共用自适应并发上限
    // --------------------------------------------------------

    static async Task<HeroResult> ScanHeroAsync(int heroId, int skinStart, int skinEnd)
    {
        int totalSlots = skinEnd >= skinStart ? skinEnd - skinStart + 1 : 0;
        if (totalSlots <= 0)
        {
            return new HeroResult(heroId, Array.Empty<SkinResult>(), new List<int>());
        }

        var results = new List<SkinResult>(totalSlots);
        var failed = new List<int>();
        int maxFound = -1;

        if (KnownHeroes.Contains(heroId))
        {
            // 已知活跃英雄：第 0 毫秒直接全量并发 00~19 槽，省掉等待 00 槽返回的 1 轮关键路径 RTT
            var allTasks = new Task<SkinResult>[totalSlots];
            for (int i = 0; i < totalSlots; i++)
            {
                allTasks[i] = CheckSkinAsync(heroId, skinStart + i);
            }

            var allResults = await Task.WhenAll(allTasks);
            for (int i = 0; i < allResults.Length; i++)
            {
                var r = allResults[i];
                if (r.Exists)
                {
                    results.Add(r);
                    if (r.SkinId > maxFound) maxFound = r.SkinId;
                }
                else if (r.Failed)
                {
                    failed.Add(r.SkinId);
                }
            }
        }
        else
        {
            var first = await CheckSkinAsync(heroId, skinStart);

            if (!first.Exists && !first.Failed)
            {
                // 00 槽 404：英雄编号不存在，跳过剩余槽位
                return new HeroResult(heroId, Array.Empty<SkinResult>(), new List<int>());
            }

            if (first.Exists)
            {
                results.Add(first);
                maxFound = first.SkinId;
            }
            else if (first.Failed)
            {
                // 空号区的 00 请求失败时先交给主程序复核。只有确认上线后才
                // 继续探测余下槽，避免网络异常时每个未知编号都再派发一整排。
                failed.Add(first.SkinId);
                return new HeroResult(heroId, results, failed);
            }

            int remain = skinEnd > skinStart ? skinEnd - skinStart : 0;
            if (remain > 0)
            {
                var subTasks = new Task<SkinResult>[remain];
                for (int i = 0; i < remain; i++)
                {
                    subTasks[i] = CheckSkinAsync(heroId, skinStart + 1 + i);
                }

                var subResults = await Task.WhenAll(subTasks);
                for (int i = 0; i < subResults.Length; i++)
                {
                    var r = subResults[i];
                    if (r.Exists)
                    {
                        results.Add(r);
                        if (r.SkinId > maxFound) maxFound = r.SkinId;
                    }
                    else if (r.Failed)
                    {
                        failed.Add(r.SkinId);
                    }
                }
            }
        }

        // 只有确认的 404 才计入连续空槽，失败的请求不能截断续探。
        foreach (int sid in failed) maxFound = Math.Max(maxFound, sid);
        if (!_stopForLimit && maxFound >= skinStart && skinEnd - maxFound < TAIL_STOP_MISSES && skinEnd < MAX_DYNAMIC_SKIN)
        {
            int nextSlot = skinEnd + 1;
            int consecutiveMisses = skinEnd - maxFound;
            int failOnlyBatches = 0;

            while (nextSlot <= MAX_DYNAMIC_SKIN && consecutiveMisses < TAIL_STOP_MISSES)
            {
                int batchSize = Math.Min(
                    TAIL_STOP_MISSES - consecutiveMisses,
                    MAX_DYNAMIC_SKIN - nextSlot + 1);

                var extTasks = new Task<SkinResult>[batchSize];
                for (int i = 0; i < batchSize; i++)
                {
                    extTasks[i] = CheckSkinAsync(heroId, nextSlot + i);
                }

                var extResults = await Task.WhenAll(extTasks);
                bool batchHit = false;
                bool batchFailed = false;

                for (int i = 0; i < extResults.Length; i++)
                {
                    var r = extResults[i];
                    if (r.Exists)
                    {
                        results.Add(r);
                        consecutiveMisses = 0;
                        batchHit = true;
                    }
                    else if (r.Failed)
                    {
                        failed.Add(r.SkinId);
                        batchFailed = true;
                        consecutiveMisses = 0;
                    }
                    else
                    {
                        consecutiveMisses++;
                    }
                }

                nextSlot += batchSize;

                if (batchHit)
                {
                    failOnlyBatches = 0;
                }
                else if (batchFailed)
                {
                    failOnlyBatches++;
                    if (failOnlyBatches >= 2 && nextSlot <= MAX_DYNAMIC_SKIN)
                        return new HeroResult(heroId, results, failed, nextSlot);
                }
            }
        }

        return new HeroResult(heroId, results, failed);
    }

    // --------------------------------------------------------
    // 检查单个资源（对应 hero_scan.py 的 check_skin）
    // --------------------------------------------------------

    static async Task<SkinResult> CheckSkinAsync(int heroId, int skinId)
    {
        string url = $"{BaseUrl}30{heroId:D3}{skinId:D2}.jpg";
        bool useRange = UseRange;

        for (int attempt = 1; attempt <= RETRIES; attempt++)
        {
            HttpResponseMessage? response = null;
            bool gateHeld = false;

            try
            {
                await Gate.WaitAsync();
                gateHeld = true;

                // 必须在排队之后检查，否则已排队的请求会略过新出现的 429 冷却。
                await WaitThrottleAsync();
                if (_stopForLimit || Volatile.Read(ref Forbidden) >= ForbiddenLimit)
                {
                    ReleaseSlot();
                    Interlocked.Increment(ref StatFailed);
                    return new SkinResult(skinId, null, Failed: true);
                }

                // 首次请求不带缓存标记，让边缘节点正常命中；
                // 重试才带上，强制回源拿最新结果
                string requestUrl = attempt > 1
                    ? url + "?_=" + CacheBuster
                    : url;

                using var request = new HttpRequestMessage(HttpMethod.Get, requestUrl)
                {
                    Version = Http.DefaultRequestVersion,
                    VersionPolicy = Http.DefaultVersionPolicy,
                };
                if (useRange)
                {
                    request.Headers.Range = FirstByteRange;
                }

                Interlocked.Increment(ref StatRequests);
                response = await Http.SendAsync(
                    request, HttpCompletionOption.ResponseHeadersRead);

                if (response.Version.Major == 2) Interlocked.Increment(ref Http2Responses);
                else Interlocked.Increment(ref Http1Responses);
                int status = (int)response.StatusCode;
                if (status == 403) Interlocked.Increment(ref Forbidden);
                if (status == 429)
                {
                    Interlocked.Increment(ref Stat429);
                    Note429(response.Headers.RetryAfter);
                    if (attempt == RETRIES) _stopForLimit = true;
                }
                else if (status == 408 || status is >= 500 and < 600)
                    Interlocked.Increment(ref StatTransient);

                // 极端保护：若遇 0 字节文件导致 416，去掉 Range 立即重试
                if (status == 416 && useRange)
                {
                    response.Dispose();
                    response = null;
                    ReleaseSlot();
                    gateHeld = false;

                    useRange = false;
                    attempt--;
                    continue;
                }

                // 429 / 5xx 是临时繁忙或限流，要重试；
                // 408 同样允许有限重试，只有 404 能判空。
                if (status == 408 || status == 429 || (status >= 500 && status < 600))
                {
                    response.Dispose();
                    response = null;
                    ReleaseSlot();
                    gateHeld = false;

                    if (!_stopForLimit && attempt < RETRIES)
                    {
                        Interlocked.Increment(ref StatRetries);
                        await Task.Delay(DelayMs(attempt));
                        continue;
                    }

                    Interlocked.Increment(ref StatFailed);
                    LogError($"{heroId}/{skinId}: HTTP {status} (attempt {attempt})");
                    return new SkinResult(skinId, null, Failed: true);
                }

                if (status != 200 && status != 206)
                {
                    bool stale = MayBeStaleCache(response);
                    response.Dispose();
                    response = null;
                    ReleaseSlot();
                    gateHeld = false;

                    // 「过期的 404」确认：首次 404 且响应可能来自
                    // 边缘缓存时，带 buster 强制回源再确认一次
                    if (status == 404 && attempt == 1 && stale)
                    {
                        Interlocked.Increment(ref StatConfirm404);
                        continue;
                    }

                    if (status != 404)
                    {
                        Interlocked.Increment(ref StatFailed);
                        LogError($"{heroId}/{skinId}: HTTP {status}");
                        return new SkinResult(skinId, null, Failed: true);
                    }
                    Interlocked.Increment(ref StatFinal404);
                    return new SkinResult(skinId, null, Failed: false);
                }

                string? lastModified = ReadLastModified(response);
                string? etag = ReadETag(response);
                response.Dispose();
                response = null;
                ReleaseSlot();
                gateHeld = false;

                // 200/206 但没有 Last-Modified：响应不完整，重试
                if (lastModified is null)
                {
                    Interlocked.Increment(ref StatInvalidTime);
                    if (attempt < RETRIES)
                    {
                        Interlocked.Increment(ref StatRetries);
                        await Task.Delay(DelayMs(attempt));
                        continue;
                    }

                    Interlocked.Increment(ref StatFailed);
                    LogError($"{heroId}/{skinId}: HTTP {status} missing or invalid Last-Modified");
                    return new SkinResult(skinId, null, Failed: true);
                }

                Interlocked.Increment(ref StatOk200);
                return new SkinResult(skinId, lastModified, Failed: false, ETag: etag);
            }
            catch (Exception ex)
            {
                response?.Dispose();
                if (ex is OperationCanceledException)
                {
                    Interlocked.Increment(ref StatTimeout);
                    NotePressure();
                }
                else if (ex is HttpRequestException { InnerException: HttpProtocolException { ErrorCode: 7 } }
                         or HttpProtocolException { ErrorCode: 7 })
                {
                    // HTTP/2 REFUSED_STREAM：降低并行压力，原任务按正常退避策略重试。
                    Interlocked.Increment(ref StatRefused);
                    NotePressure();
                }
                else Interlocked.Increment(ref StatNetwork);
                if (gateHeld)
                {
                    ReleaseSlot();
                }

                if (!_stopForLimit && attempt < RETRIES)
                {
                    Interlocked.Increment(ref StatRetries);
                    await Task.Delay(DelayMs(attempt));
                    continue;
                }

                Interlocked.Increment(ref StatFailed);
                LogError($"{heroId}/{skinId}: {ex.GetType().Name}: {ex.Message}");
                return new SkinResult(skinId, null, Failed: true);
            }
        }

        return new SkinResult(skinId, null, Failed: true);
    }

    // --------------------------------------------------------
    // 工具
    // --------------------------------------------------------

    static void LogError(string message)
    {
        lock (PrintLock)
        {
            Console.Error.WriteLine(message);
        }
    }

    static string? ReadLastModified(HttpResponseMessage response)
    {
        // Last-Modified 是实体头，.NET 把它放在 Content.Headers 而不是 response.Headers
        if (response.Content.Headers.TryGetValues("Last-Modified", out var values))
        {
            string? raw = values.FirstOrDefault();
            if (string.IsNullOrEmpty(raw))
            {
                return null;
            }

            // GMT → 北京时间 UTC+8（解析失败交给重试，禁止写入原始异常值）
            if (DateTimeOffset.TryParseExact(
                    raw, "r", CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal,
                    out var parsed))
            {
                return parsed.ToOffset(TimeSpan.FromHours(8))
                             .ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }

            return null;
        }

        return null;
    }

    static string? ReadETag(HttpResponseMessage response)
    {
        string? raw = response.Headers.ETag?.Tag;
        if (string.IsNullOrEmpty(raw) && response.Headers.TryGetValues("ETag", out var values))
        {
            raw = values.FirstOrDefault();
        }
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }
        string cleaned = raw.Trim();
        if (cleaned.StartsWith("W/", StringComparison.OrdinalIgnoreCase))
        {
            cleaned = cleaned.Substring(2).Trim();
        }
        cleaned = cleaned.Trim('"').ToLowerInvariant();
        return cleaned.Length > 0 ? cleaned : null;
    }

    static void ParseKnownHeroes(string csv)
    {
        if (string.IsNullOrWhiteSpace(csv)) return;
        foreach (string part in csv.Split(',', StringSplitOptions.RemoveEmptyEntries))
        {
            if (int.TryParse(part.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id))
            {
                KnownHeroes.Add(id);
            }
        }
    }

    static bool MayBeStaleCache(HttpResponseMessage response)
    {
        // 腾讯 CDN 的标记头是 X-Cache-Lookup，可能多段连在一起：
        // 出现过 MISS 说明刚回源，404 可信；全是 HIT 才需要确认。
        // 其他 CDN 用标准 X-Cache / Age 兜底；
        // 什么线索都没有时保守当成缓存。
        if (response.Headers.TryGetValues("X-Cache-Lookup", out var lookup))
        {
            string l = string.Join(",", lookup);
            if (l.Length > 0)
            {
                return !l.Contains("MISS", StringComparison.OrdinalIgnoreCase);
            }
        }

        if (response.Headers.TryGetValues("X-Cache", out var xCache))
        {
            string x = string.Join(",", xCache);
            if (x.Contains("MISS", StringComparison.OrdinalIgnoreCase)) return false;
            if (x.Contains("HIT", StringComparison.OrdinalIgnoreCase)) return true;
        }

        if (response.Headers.TryGetValues("Age", out var ages) &&
            int.TryParse(ages.FirstOrDefault(), NumberStyles.Integer,
                         CultureInfo.InvariantCulture, out int age))
        {
            return age > 0;
        }

        return true;
    }

    static int DelayMs(int attempt)
    {
        // 0.5s * 次数 + 0.1~0.6s 抖动，把重试时刻错开
        double seconds = RETRY_DELAY * attempt
                         + 0.1 + Random.Shared.NextDouble() * 0.5;
        return (int)(seconds * 1000);
    }

    // 不抢占正在途中的请求。出现压力时，随请求自然结束逐步收回名额。
    // 每轮重新初始化，不影响下一次扫描和用户指定的低并发。
    static void ReduceLimit()
    {
        int next = Math.Max(128, _limit / 2);
        if (next >= _limit) return;
        _retire += _limit - next;
        _limit = next;
    }

    static void ReleaseSlot()
    {
        lock (ThrottleLock)
        {
            if (_retire > 0)
            {
                _retire--;
                return;
            }
        }
        Gate.Release();
    }

    static void NotePressure()
    {
        lock (ThrottleLock)
        {
            long now = Environment.TickCount64;
            if (now - _pressureWindowStart >= 1000)
            {
                _pressureWindowStart = now;
                _pressureCount = 0;
            }
            if (++_pressureCount == PRESSURE_THRESHOLD) ReduceLimit();
        }
    }

    static void Note429(RetryConditionHeaderValue? retryAfter)
    {
        var wait = retryAfter?.Delta ?? (retryAfter?.Date - DateTimeOffset.UtcNow);
        double delayMs = Math.Max(THROTTLE_MS, Math.Ceiling(wait?.TotalMilliseconds ?? 0));
        lock (ThrottleLock)
        {
            long now = Environment.TickCount64;
            if (_throttleUntilMs <= now) ReduceLimit();
            double extra = delayMs - Math.Max(0, _throttleUntilMs - now);
            if (extra <= 0) return;
            if (_cooldownBudgetUsed + extra > MAX_COOLDOWN_MS)
            {
                _stopForLimit = true;
                return;
            }
            _cooldownBudgetUsed += (long)extra;
            _throttleUntilMs = now + (long)delayMs;
        }
    }

    static async Task WaitThrottleAsync()
    {
        while (!_stopForLimit)
        {
            long wait = Volatile.Read(ref _throttleUntilMs) - Environment.TickCount64;
            if (wait <= 0) return;
            await Task.Delay((int)Math.Min(wait, 500));
        }
    }

    static bool IsPriorityHeroBand(int heroId) =>
        (heroId >= 100 && heroId <= 220) ||
        (heroId >= 305 && heroId <= 320) ||
        (heroId >= 500 && heroId <= 670);

    static int[] BuildCriticalPathOrder(int start, int count)
    {
        if (count <= 0) return Array.Empty<int>();
        var ids = new int[count];
        int writeIdx = 0;

        // 1) 已知活跃英雄最先派发（第 0 毫秒直接 20 槽全扇出）
        for (int i = 0; i < count; i++)
        {
            int id = start + i;
            if (KnownHeroes.Contains(id))
            {
                ids[writeIdx++] = id;
            }
        }
        // 2) 其余活跃号段其次派发
        for (int i = 0; i < count; i++)
        {
            int id = start + i;
            if (!KnownHeroes.Contains(id) && IsPriorityHeroBand(id))
            {
                ids[writeIdx++] = id;
            }
        }
        // 3) 剩余号段最后派发
        for (int i = 0; i < count; i++)
        {
            int id = start + i;
            if (!KnownHeroes.Contains(id) && !IsPriorityHeroBand(id))
            {
                ids[writeIdx++] = id;
            }
        }
        return ids;
    }

    static void FlushStdout()
    {
        lock (PrintLock)
        {
            if (_unflushedLines > 0)
            {
                StdoutStream.Flush();
                _unflushedLines = 0;
                _lastFlushMs = Environment.TickCount64;
            }
        }
    }

    static void Emit(HeroResult hero)
    {
        var buffer = new ArrayBufferWriter<byte>(256);
        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            writer.WriteNumber("hero_id", hero.HeroId);
            writer.WriteNumber("failed", hero.Failed);
            if (hero.Failed > 0)
            {
                writer.WriteStartArray("failed_slots");
                foreach (int sid in hero.FailedSlots) writer.WriteNumberValue(sid);
                writer.WriteEndArray();
                if (Volatile.Read(ref Forbidden) > 0) writer.WriteBoolean("restricted", true);
                if (_stopForLimit) writer.WriteBoolean("rate_limited", true);
                if (hero.TailNext is int next) writer.WriteNumber("tail_next", next);
            }
            writer.WriteStartArray("results");
            for (int i = 0; i < hero.Results.Count; i++)
            {
                var r = hero.Results[i];
                writer.WriteStartObject();
                writer.WriteNumber("skin_id", r.SkinId);
                writer.WriteString("lm", r.LastModified);
                if (!string.IsNullOrEmpty(r.ETag))
                {
                    writer.WriteString("etag", r.ETag);
                }
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteEndObject();
        }

        var nl = buffer.GetSpan(1);
        nl[0] = (byte)'\n';
        buffer.Advance(1);

        lock (PrintLock)
        {
            StdoutStream.Write(buffer.WrittenSpan);
            _unflushedLines++;
            long now = Environment.TickCount64;
            if (now - _lastFlushMs >= 40 || _unflushedLines >= 32 || hero.Failed > 0)
            {
                StdoutStream.Flush();
                _unflushedLines = 0;
                _lastFlushMs = now;
            }
        }
    }
}
