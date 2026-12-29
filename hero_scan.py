# -*- coding: utf-8 -*-
import concurrent.futures
import hashlib
import json
import os
import queue
import random
import subprocess
import sys
import tempfile
import threading
import time
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime

# 共用常量与工具：Excel 路径 / 槽位范围 / 表头解析 / URL 拼装 / 官网英雄名
# （common.py 和本脚本在同一目录，Python 会自动找到）
from common import (
    APP_DIR,
    EXCEL_FILE,
    SKIN_END,
    SKIN_START,
    MAX_DYNAMIC_SKIN,
    parse_header_row_full,
    ensure_slot_columns_ordered,
    fetch_official_hero_names as _common_fetch_hero_names,
    is_priority_hero_band,
    skin_image_url,
)

# 海报增量保存是本机自用功能（poster_save.py 不进仓库）：
# 仅在「已命名皮肤的 Last-Modified 更新」时顺带刷新本地海报，
# 没有 poster_save.py 时自动跳过，不影响 GitHub 仓库的独立运行。
try:
    from poster_save import HOK_POST_DIR as _HOK_POST_DIR, refresh_posters as _refresh_posters
except ImportError:
    _HOK_POST_DIR = ""
    _refresh_posters = None


# ============================================================
# 配置
# ============================================================

# 英雄编号范围
HERO_START = 1
HERO_END = 999

# 并发线程（仅在降级到 Python 引擎时使用）
THREADS = 192

# 请求超时时间
TIMEOUT = 10

# 单个地址失败后的重试次数
RETRIES = 3

# 每次重试前的等待秒数（按重试次数递增）
RETRY_DELAY = 0.5

# 缓存标记：只在重试时带上，强制回源拿最新结果
CACHE_BUSTER = str(int(time.time() * 1000))

# C# 扫描引擎：同目录存在 hero_scan_cs.exe 就优先使用，
# 不存在或启动失败自动退回下方的 Python 多线程引擎
CS_EXE = os.path.join(APP_DIR, "hero_scan_cs.exe")
CS_THREADS = 512

# C# 引擎错误日志超过 1MB 自动轮转
CS_LOG_MAX_BYTES = 1024 * 1024

# 尾部自适应续探（与 C# 引擎保持一致，连续四个确认空槽后停止）
TAIL_STOP_MISSES = 4


# ============================================================
# 懒加载 requests（走 C# 引擎时省掉 ~0.36s 导入耗时）
# ============================================================

_requests_mod = None
_requests_lock = threading.Lock()


def _get_requests():

    global _requests_mod

    if _requests_mod is None:
        with _requests_lock:
            if _requests_mod is None:
                import requests as _req
                _requests_mod = _req

    return _requests_mod


# ============================================================
# Session（Python 后备引擎用）
# ============================================================

thread_local = threading.local()


def get_session():

    if not hasattr(thread_local, "session"):

        requests = _get_requests()
        session = requests.Session()
        # 国内腾讯 CDN 直连，不读系统/环境变量 HTTP 代理
        session.trust_env = False

        session.headers.update({
            "User-Agent": "Mozilla/5.0",
            # 让 CDN 回源校验，不要直接返回边缘节点上的过期副本
            "Cache-Control": "no-cache",
            "Pragma": "no-cache",
        })

        thread_local.session = session

    return thread_local.session


# ============================================================
# 全局 429 冷却（重试风暴的刹车）
# ============================================================

_throttle_lock = threading.Lock()
MAX_COOLDOWN = 30.0


def _note_429(audit, header, final):
    # Retry-After 可能是秒数，也可能是 HTTP 日期。并发响应的重叠时间只计算一次。
    value = (header or "").strip()
    try:
        delay = int(value) if value.isascii() and value.isdecimal() else (
            parsedate_to_datetime(value).timestamp() - time.time()
        )
    except (ValueError, TypeError, OverflowError, OSError):
        delay = 1
    with _throttle_lock:
        now = time.monotonic()
        extra = max(1, delay) - max(0, audit.throttle_until - now)
        if final or audit.cooldown_used + extra > MAX_COOLDOWN:
            audit.rate_limited = True
        elif extra > 0:
            audit.cooldown_used += extra
            audit.throttle_until = now + max(1, delay)


def _wait_throttle(audit):
    while True:
        with _throttle_lock:
            if audit.rate_limited or audit.forbidden >= FORBIDDEN_LIMIT:
                return False
            wait = audit.throttle_until - time.monotonic()
        if wait <= 0:
            return True
        time.sleep(min(wait, 0.5))


# ============================================================
# 判断一个 404 响应是不是可能来自边缘节点的旧缓存
# ============================================================

def _may_be_stale_cache(response):

    lookup = response.headers.get("X-Cache-Lookup") or ""

    if lookup:
        return "MISS" not in lookup.upper()

    x_cache = (response.headers.get("X-Cache") or "").upper()

    if x_cache:
        if "MISS" in x_cache:
            return False
        if "HIT" in x_cache:
            return True

    age = response.headers.get("Age")

    try:
        return int(age) > 0
    except (TypeError, ValueError):
        return True


# ============================================================
# 检查单个资源（Python 后备引擎）
# ============================================================

# 大范围故障时避免在一轮内重复请求整张表。
MAX_RECHECK_SLOTS = 64
MAX_MISSING_HEROES = 16
FORBIDDEN_LIMIT = 5


class ScanAudit:
    def __init__(self, ends=None):
        self.failed = set()
        self.seen = set()
        self.known = set()
        self.ends = ends if ends is not None else {}
        self.forbidden = 0
        self.rate_limited = False
        self.throttle_until = self.cooldown_used = 0.0
        self.tail_next = {}

    @property
    def restricted(self):
        return self.rate_limited or self.forbidden > 0


def check_skin(hero_id, skin_id, *, fresh=False, audit=None):

    audit = audit or ScanAudit()
    requests = _get_requests()
    url = skin_image_url(hero_id, skin_id)
    use_range = True

    # 用 GET + Range: bytes=0-0：
    # 1. 和普通 GET 共享同一份边缘缓存（避开 HEAD 缓存不同步的坑）；
    # 2. 206 响应正文仅 1 字节，读掉后连接可直接复用（不会下载 200KB 图片也不会销毁连接）；
    # 3. 极端情况遇 0 字节文件返回 416 时自动回退普通 GET。
    attempt = 1
    while attempt <= RETRIES:

        if not _wait_throttle(audit):
            break

        try:

            session = get_session()
            req_headers = {"Range": "bytes=0-0"} if use_range else None

            response = session.get(
                url,
                timeout=TIMEOUT,
                allow_redirects=True,
                stream=True,
                headers=req_headers,
                params=(
                    {"_": str(time.time_ns()) if fresh else CACHE_BUSTER}
                    if fresh or attempt > 1
                    else None
                ),
            )

            try:

                status = response.status_code

                # 0 字节文件触发 416：去掉 Range 立即重发，不消耗重试次数
                if status == 416 and use_range:
                    response.content
                    use_range = False
                    continue

                if status in (408, 429) or 500 <= status < 600:
                    if status == 429:
                        _note_429(audit, response.headers.get("Retry-After"), attempt == RETRIES)
                        if audit.rate_limited:
                            break
                    response.content

                    if attempt < RETRIES:
                        time.sleep(
                            RETRY_DELAY * attempt
                            + random.uniform(0.1, 0.6)
                        )
                        attempt += 1
                        continue

                    return {
                        "hero_id": hero_id,
                        "skin_id": skin_id,
                        "exists": False,
                        "failed": True,
                    }

                if status not in (200, 206):
                    if status != 404:
                        if status == 403:
                            with _throttle_lock:
                                audit.forbidden += 1
                        break
                    # 读掉 404 的小错误体，复用长连接
                    response.content

                    if (
                        status == 404
                        and attempt == 1
                        and _may_be_stale_cache(response)
                    ):
                        attempt += 1
                        continue

                    return {
                        "hero_id": hero_id,
                        "skin_id": skin_id,
                        "exists": False,
                    }

                # 206 正文只有 1 字节，读掉即可复用连接；200 不读大图片正文
                if status == 206:
                    response.content

                last_modified = response.headers.get("Last-Modified", "")

                try:
                    dt = parsedate_to_datetime(last_modified)
                    if dt.tzinfo is None:
                        dt = dt.replace(tzinfo=timezone.utc)
                    dt = dt.astimezone(timezone(timedelta(hours=8)))
                    last_modified = dt.strftime("%Y-%m-%d %H:%M:%S")
                except (ValueError, TypeError, OverflowError):
                    if attempt >= RETRIES:
                        break
                    time.sleep(RETRY_DELAY * attempt)
                    attempt += 1
                    continue

                raw_etag = (response.headers.get("ETag") or "").strip()
                if raw_etag.upper().startswith("W/"):
                    raw_etag = raw_etag[2:].strip()
                etag = raw_etag.strip('"').lower()

                return {
                    "hero_id": hero_id,
                    "skin_id": skin_id,
                    "exists": True,
                    "last_modified": last_modified,
                    "etag": etag,
                }

            finally:
                response.close()

        except requests.RequestException:

            if attempt < RETRIES:
                time.sleep(
                    RETRY_DELAY * attempt
                    + random.uniform(0.1, 0.6)
                )
                attempt += 1
                continue
            break

    return {
        "hero_id": hero_id,
        "skin_id": skin_id,
        "exists": False,
        "failed": True,
    }


# ============================================================
# 扫描一个英雄（保留独立接口）
# ============================================================

def scan_hero(hero_id):

    results = []
    failed = 0

    audit = ScanAudit()
    first = check_skin(hero_id, SKIN_START, audit=audit)

    if first["exists"]:
        results.append(first)
    elif first.get("failed"):
        return hero_id, results, 1
    else:
        return hero_id, results, failed

    for skin_id in range(SKIN_START + 1, SKIN_END + 1):
        result = check_skin(hero_id, skin_id, audit=audit)
        if result["exists"]:
            results.append(result)
        elif result.get("failed"):
            failed += 1

    return hero_id, results, failed


# ============================================================
# Python 多线程全量扫描（后备引擎，同样采用 00 槽命中后全并行扇出）
# ============================================================

def scan_with_python(total_heroes, audit=None, hero_ids=None, *, confirmed_first=None):
    audit = audit or ScanAudit()

    # 仅收取已完成的请求。每次 wait 全部未结束任务会反复注册、拆除回调。
    ready = queue.SimpleQueue()
    pending = {}

    def submit(hid, phase, sid):
        if phase == "first" and confirmed_first is not None:
            fut = concurrent.futures.Future()
            fut.set_result(confirmed_first[hid])
        else:
            fut = executor.submit(check_skin, hid, sid, audit=audit)
        pending[fut] = (hid, phase, sid)
        fut.add_done_callback(ready.put)

    all_results = {}
    total_failed = 0
    scan_errors = 0
    skipped_heroes = 0
    completed = 0
    interrupted = False

    # 每个命中 00 槽的英雄在并行槽位收齐前暂存结果
    hero_state = {}
    last_print_ts = 0.0
    last_printed_completed = -1

    def _report_progress(force=False):
        nonlocal last_print_ts, last_printed_completed
        if confirmed_first is not None or completed == last_printed_completed:
            return
        now = time.monotonic()
        if force or completed == total_heroes or (now - last_print_ts) >= 0.05:
            last_print_ts = now
            last_printed_completed = completed
            print(
                f"\r扫描进度：{completed}/{total_heroes}",
                end="",
                flush=True,
            )

    def _finish_hero(hid, st):
        nonlocal total_failed, completed
        hero_state.pop(hid, None)
        total_failed += st["failed"]
        if st["results"]:
            st["results"].sort(key=lambda x: x["skin_id"])
            all_results[hid] = st["results"]
        completed += 1
        _report_progress()

    def _maybe_extend_or_finish(hid, st):
        if audit.rate_limited and not st.get("in_tail"):
            _finish_hero(hid, st)
            return
        # 尾部自适应续探：与 C# 引擎保持一致
        if not st.get("in_tail"):
            end = audit.ends.get(hid, SKIN_END)
            max_found = max((r["skin_id"] for r in st["results"]), default=-1)
            max_found = max(max_found, st.get("last_failed", -1))
            if max_found < SKIN_START or end - max_found >= TAIL_STOP_MISSES or end >= MAX_DYNAMIC_SKIN:
                _finish_hero(hid, st)
                return
            st["in_tail"] = True
            st["next_slot"] = end + 1
            st["consec_misses"] = end - max_found
            st["fail_only_batches"] = 0
        else:
            batch_res = st.pop("tail_batch", {})
            batch_hit = False
            batch_failed = False
            for sid in sorted(batch_res):
                r = batch_res[sid]
                if r["exists"]:
                    st["results"].append(r)
                    st["consec_misses"] = 0
                    batch_hit = True
                elif r.get("failed"):
                    st["failed"] += 1
                    st["consec_misses"] = 0
                    batch_failed = True
                else:
                    st["consec_misses"] += 1

            if batch_hit:
                st["fail_only_batches"] = 0
            elif batch_failed:
                st["fail_only_batches"] += 1
                if st["fail_only_batches"] >= 2:
                    if st["next_slot"] <= MAX_DYNAMIC_SKIN:
                        audit.tail_next[hid] = st["next_slot"]
                    _finish_hero(hid, st)
                    return

        if audit.rate_limited or st["next_slot"] > MAX_DYNAMIC_SKIN or st["consec_misses"] >= TAIL_STOP_MISSES:
            _finish_hero(hid, st)
            return

        batch_size = min(
            TAIL_STOP_MISSES - st["consec_misses"],
            MAX_DYNAMIC_SKIN - st["next_slot"] + 1,
        )
        start_s = st["next_slot"]
        st["next_slot"] = start_s + batch_size
        st["left"] = batch_size
        st["tail_batch"] = {}
        for sid in range(start_s, start_s + batch_size):
            submit(hid, "tail", sid)

    executor = concurrent.futures.ThreadPoolExecutor(max_workers=8 if confirmed_first is not None else THREADS)

    try:
        # 第一波：并发探测所有英雄的 00 槽（活跃英雄号段优先派发，消除队尾并发饥饿）
        ordered_hero_ids = sorted(
            hero_ids if hero_ids is not None else range(HERO_START, HERO_END + 1),
            key=lambda hid: (0 if is_priority_hero_band(hid) else 1, hid),
        )
        for hero_id in ordered_hero_ids:
            submit(hero_id, "first", SKIN_START)

        while pending:
            try:
                fut = ready.get(timeout=0.25)
            except queue.Empty:
                continue
            hero_id, phase, sid = pending.pop(fut)

            try:
                res = fut.result()
            except Exception:
                res = {"hero_id": hero_id, "skin_id": sid, "exists": False, "failed": True}
            if res.get("failed"):
                audit.failed.add((hero_id, sid))
            if phase == "first":
                audit.seen.add(hero_id)
                if not res["exists"] and not res.get("failed") and hero_id not in audit.known:
                    # 00 槽 404：空号直接跳过
                    skipped_heroes += 1
                    completed += 1
                    _report_progress()
                    continue

                if res.get("failed") and (audit.restricted or hero_id not in audit.known):
                    total_failed += 1
                    completed += 1
                    _report_progress()
                    continue
                results = [res] if res["exists"] else []
                failed = 1 if res.get("failed") else 0

                remain_slots = range(SKIN_START + 1, audit.ends.get(hero_id, SKIN_END) + 1)
                if not remain_slots:
                    st = {"results": results, "failed": failed, "left": 0}
                    hero_state[hero_id] = st
                    _maybe_extend_or_finish(hero_id, st)
                    continue

                # 00 槽命中/失败：把 01~19 槽全部并入同一线程池并发扫描
                hero_state[hero_id] = {
                    "results": results,
                    "failed": failed,
                    "left": len(remain_slots),
                    "last_failed": 0 if failed else -1,
                }
                for s in remain_slots:
                    submit(hero_id, "main", s)
            elif phase == "main":
                st = hero_state.get(hero_id)
                if st is None:
                    continue
                if res["exists"]:
                    st["results"].append(res)
                elif res.get("failed"):
                    st["failed"] += 1
                    st["last_failed"] = max(st["last_failed"], sid)
                st["left"] -= 1

                if st["left"] == 0:
                    _maybe_extend_or_finish(hero_id, st)
            else:
                # phase == "tail"
                st = hero_state.get(hero_id)
                if st is None:
                    continue
                st["tail_batch"][sid] = res
                st["left"] -= 1
                if st["left"] == 0:
                    _maybe_extend_or_finish(hero_id, st)

        _report_progress(force=True)

    except KeyboardInterrupt:
        if confirmed_first is not None:
            executor.shutdown(wait=False, cancel_futures=True)
            raise
        interrupted = True
        # 已经扫出部分结果的英雄也保留，不白跑
        for hid, st in hero_state.items():
            if st["results"]:
                st["results"].sort(key=lambda x: x["skin_id"])
                all_results[hid] = st["results"]
            total_failed += st["failed"]

        executor.shutdown(wait=False, cancel_futures=True)
    else:
        executor.shutdown(wait=True)

    return (
        all_results,
        total_failed,
        scan_errors,
        skipped_heroes,
        interrupted,
        completed,
    )


# ============================================================
# 官网英雄列表（复用 common.py 标准库实现）
# ============================================================

def fetch_official_hero_names():

    return _common_fetch_hero_names(timeout=5, warn_on_error=True)


# ============================================================
# C# 引擎：拉起 hero_scan_cs.exe 并按英雄收结果
# ============================================================

def _rotate_log_if_needed(path, max_bytes=CS_LOG_MAX_BYTES):

    try:
        if os.path.exists(path) and os.path.getsize(path) > max_bytes:
            os.replace(path, path + ".old")
    except OSError:
        pass


def _local_poster_matches_etag(hero_id, skin_id, server_etag):
    """若本机海报库存在该槽位原画且 SHA-1 与服务器 40 位 ETag 一致，说明原画字节未变"""
    if not _HOK_POST_DIR or not server_etag or len(server_etag) != 40:
        return False
    path = os.path.join(_HOK_POST_DIR, f"30{hero_id:03d}{skin_id:02d}.jpg")
    try:
        if not os.path.isfile(path) or os.path.getsize(path) < 1024:
            return False
        h = hashlib.sha1()
        with open(path, "rb") as f:
            while True:
                chunk = f.read(65536)
                if not chunk:
                    break
                h.update(chunk)
        return h.hexdigest().lower() == server_etag.lower()
    except OSError:
        return False


def _index_sheet(zf, sheet_name):
    """仅供快速索引。原始工作簿仍由 openpyxl 完整读取并保留所有空格和样式。"""
    # 常用表中有数万条仅含样式、没有值的自闭合单元格。在内存副本中过滤
    # openpyxl 的这一种确切写法。大表保持流式解析，其他写法交给 XML 解析器。
    if zf.getinfo(sheet_name).file_size > 8 * 1024 * 1024:
        return zf.open(sheet_name)
    import io
    import re
    data = zf.read(sheet_name)
    if b"<![CDATA[" not in data:
        data = re.sub(rb'<c r="[A-Z]+[0-9]+" s="[0-9]+" t="n"/>', b"", data)
    return io.BytesIO(data)


def _quick_read_known_heroes(excel_path, ends=None):
    """
    用纯标准库 zipfile + XML 在 ~30ms 内抽出表内已有 00 槽的活跃英雄编号，
    供 hero_scan_cs 第 0 毫秒全扇出（零 openpyxl 启动开销）。
    """
    if not os.path.exists(excel_path):
        return []
    known = []
    try:
        with zipfile.ZipFile(excel_path, "r") as zf:
            names = zf.namelist()
            shared = []
            if "xl/sharedStrings.xml" in names:
                with zf.open("xl/sharedStrings.xml") as sf:
                    for _, elem in ET.iterparse(sf, events=("end",)):
                        if elem.tag.endswith("}si") or elem.tag == "si":
                            shared.append("".join(elem.itertext()))
                            elem.clear()

            sheet_name = "xl/worksheets/sheet1.xml"
            if sheet_name not in names:
                for n in names:
                    if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"):
                        sheet_name = n
                        break
                else:
                    return []

            def _cell_val(c_elem):
                t = c_elem.attrib.get("t", "")
                if t == "inlineStr":
                    return "".join(c_elem.itertext()).strip()
                v = None
                for ch in c_elem:
                    if ch.tag.endswith("}v") or ch.tag == "v":
                        v = (ch.text or "").strip()
                        break
                if v is None:
                    return ""
                if t == "s":
                    try:
                        return shared[int(v)].strip()
                    except (ValueError, IndexError):
                        return ""
                return v

            def _col_ref(r_attr):
                letters = []
                for ch in r_attr:
                    if ch.isalpha():
                        letters.append(ch)
                    else:
                        break
                return "".join(letters)

            extra_cols = {}
            lm0_col = None
            row_idx = 0
            with _index_sheet(zf, sheet_name) as shf:
                for _, elem in ET.iterparse(shf, events=("end",)):
                    if not (elem.tag.endswith("}row") or elem.tag == "row"):
                        continue
                    row_idx += 1
                    if row_idx == 1:
                        for c in elem:
                            if not (c.tag.endswith("}c") or c.tag == "c"):
                                continue
                            label = _cell_val(c)
                            if label == f"{SKIN_START:02d}-Last-Modified":
                                lm0_col = _col_ref(c.attrib.get("r", ""))
                            elif label.endswith("-Last-Modified") and label[:2].isdigit():
                                if int(label[:2]) > SKIN_END:
                                    extra_cols[_col_ref(c.attrib.get("r", ""))] = int(label[:2])
                        elem.clear()
                        if not lm0_col:
                            return []
                        continue

                    hid_str = ""
                    last_slot = SKIN_END
                    has_lm0 = False
                    for c in elem:
                        if not (c.tag.endswith("}c") or c.tag == "c"):
                            continue
                        col_letters = _col_ref(c.attrib.get("r", ""))
                        if col_letters == "A":
                            hid_str = _cell_val(c)
                        elif col_letters == lm0_col:
                            has_lm0 = bool(_cell_val(c))
                            if hid_str and (not has_lm0 or not extra_cols):
                                break
                        elif col_letters in extra_cols and _cell_val(c):
                            last_slot = max(last_slot, extra_cols[col_letters])
                    elem.clear()
                    if has_lm0 and hid_str:
                        try:
                            known.append(int(hid_str))
                            if ends is not None and last_slot > SKIN_END:
                                ends[int(hid_str)] = last_slot
                        except ValueError:
                            pass
    except Exception:
        return []
    return sorted(set(known))


def scan_with_cs(total_heroes, known_heroes=None, audit=None):

    """
    调用同目录的 hero_scan_cs.exe 扫描。

    返回: (all_results, total_failed, scan_errors, skipped_heroes,
           interrupted, completed, returncode)
    """

    all_results = {}
    total_failed = 0
    scan_errors = 0
    skipped_heroes = 0
    completed = 0
    interrupted = False
    last_print_ts = 0.0

    audit = audit or ScanAudit()
    stderr_path = os.path.join(APP_DIR, "hero_scan_cs_error.log")
    _rotate_log_if_needed(stderr_path)

    with open(stderr_path, "a", encoding="utf-8") as stderr_fh:

        cmd = [
            CS_EXE,
            str(HERO_START),
            str(HERO_END),
            str(CS_THREADS),
            str(SKIN_START),
            str(SKIN_END),
        ]
        if audit.ends:
            cmd.append("--ends=" + ",".join(f"{h}:{sid}" for h, sid in audit.ends.items()))
        if known_heroes:
            cmd.append("--known=" + ",".join(str(h) for h in known_heroes))

        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=stderr_fh,
            text=True,
            encoding="utf-8",
            errors="replace",
            cwd=APP_DIR,
            creationflags=(
                subprocess.CREATE_NO_WINDOW
                if os.name == "nt"
                else 0
            ),
        )

        try:

            for line in proc.stdout:

                line = line.strip()

                if not line:
                    continue

                try:
                    record = json.loads(line)
                except ValueError:
                    scan_errors += 1
                    continue

                try:
                    hero_id = record["hero_id"]
                    if (type(hero_id) is not int or not HERO_START <= hero_id <= HERO_END
                            or hero_id in audit.seen):
                        raise ValueError("英雄编号异常或重复")
                    failed = record["failed"]
                    failed_ids = record.get("failed_slots", [])
                    tail_next = record.get("tail_next")
                    results = [
                        {"skin_id": item["skin_id"], "last_modified": item["lm"],
                         "etag": item.get("etag") or "", "exists": True}
                        for item in record["results"]
                    ]
                    ids = failed_ids + [r["skin_id"] for r in results]
                    if (type(failed) is not int or failed < 0
                            or (failed_ids and len(failed_ids) != failed)
                            or any(type(i) is not int or not SKIN_START <= i <= MAX_DYNAMIC_SKIN for i in ids)
                            or (tail_next is not None and (type(tail_next) is not int or not failed_ids
                                or not max(SKIN_END, *ids) < tail_next <= MAX_DYNAMIC_SKIN))
                            or len(set(ids)) != len(ids)
                            or any(not isinstance(r["etag"], str) for r in results)):
                        raise ValueError("槽位结果异常")
                except (KeyError, ValueError, TypeError, AttributeError):
                    scan_errors += 1
                    continue
                audit.seen.add(hero_id)
                audit.failed.update((hero_id, sid) for sid in failed_ids)
                if record.get("restricted"):
                    audit.forbidden = FORBIDDEN_LIMIT
                if record.get("rate_limited"):
                    audit.rate_limited = True
                if tail_next is not None:
                    audit.tail_next[hero_id] = tail_next

                completed += 1
                total_failed += failed

                if results:
                    all_results[hero_id] = results
                elif not failed:
                    skipped_heroes += 1

                now = time.monotonic()
                if completed == total_heroes or (now - last_print_ts) >= 0.05:
                    last_print_ts = now
                    print(
                        f"\r扫描进度：{completed}/{total_heroes}",
                        end="",
                        flush=True,
                    )

        except KeyboardInterrupt:
            interrupted = True
            proc.terminate()

        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()

    returncode = proc.returncode

    if returncode not in (0, None) and not interrupted:
        print()
        print(
            f"注意：C# 引擎异常退出"
            f"（返回码 {returncode}，"
            f"详情见 hero_scan_cs_error.log），"
            f"本次只完成 {completed}/{total_heroes} 个英雄。"
        )

    return (
        all_results,
        total_failed,
        scan_errors,
        skipped_heroes,
        interrupted,
        completed,
        returncode,
    )


# ============================================================
# 并行加载 openpyxl 与 Excel（与扫描重叠，省掉 ~0.57s 串行等待）
# ============================================================

def _load_or_create_excel():

    from openpyxl import Workbook, load_workbook

    if os.path.exists(EXCEL_FILE):
        excel_existed = True
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
    else:
        excel_existed = False
        wb = Workbook()
        ws = wb.active
        ws.title = "皮肤资源"

    # 防止打开了别的工作表或手动插入重复列时，把数据写到错误的位置。
    if excel_existed:
        _, _, lm_cols = parse_header_row_full(c.value for c in ws[1])
        if SKIN_START not in lm_cols:
            raise ValueError("当前工作表缺少 00-Last-Modified 表头，已保留原表，请检查工作表。")

    # 确保基本表头与皮肤列（00 槽无品质列，01+ 槽含「XX-皮肤品质」列）顺序完整
    (
        ws,
        schema_migrated,
        skin_name_columns,
        skin_quality_columns,
        last_modified_columns,
    ) = ensure_slot_columns_ordered(wb, ws, SKIN_END)

    # 找已有英雄
    hero_rows = {}

    for row in range(2, ws.max_row + 1):
        hero_id = ws.cell(row=row, column=1).value
        if hero_id is None:
            continue
        try:
            hid = int(str(hero_id).strip())
        except ValueError:
            raise ValueError(f"第 {row} 行英雄编号无效，已保留原表。") from None
        if hid in hero_rows:
            raise ValueError(f"英雄编号 {hid:03d} 重复（第 {hero_rows[hid]} 行和第 {row} 行），已保留原表。")
        hero_rows[hid] = row

    return (
        wb,
        ws,
        excel_existed,
        schema_migrated,
        skin_name_columns,
        skin_quality_columns,
        last_modified_columns,
        hero_rows,
    )


# ============================================================
# 主程序
# ============================================================

def _reveal_active_hero(ws, row, original_col):
    """仅更新 00 时间非空这一种筛选，保留自定义筛选和手动隐藏。"""
    from openpyxl.utils.cell import range_boundaries

    af = ws.auto_filter
    if not af.ref or len(af.filterColumn) != 1 or row not in ws.row_dimensions:
        return
    left, top, _, bottom = range_boundaries(af.ref)
    col = af.filterColumn[0]
    if not (top < row <= bottom and col.colId + left == original_col and col.customFilters):
        return
    filters = col.customFilters.customFilter
    if len(filters) == 1 and filters[0].operator == "notEqual" and not str(filters[0].val or "").strip():
        ws.row_dimensions[row].hidden = False


def _valid_time(value):
    if not isinstance(value, str) or len(value) != 19:
        return False
    try:
        return datetime.fromisoformat(value).strftime("%Y-%m-%d %H:%M:%S") == value
    except ValueError:
        return False


def _review_results(results, audit, ws, rows, time_cols, interrupted):
    """只复核失败、时间异常和已登记但本次缺失的槽。绝不因缺失清除已有格子。"""
    previous = {}
    for hid, row in rows.items():
        if hid not in audit.seen:
            continue
        for sid, col in time_cols.items():
            value = ws.cell(row=row, column=col).value
            if value:
                previous[hid, sid] = str(value).strip()

    def valid(key, item):
        new = item.get("last_modified")
        old = previous.get(key)
        return _valid_time(new) and not (old and new < old and _valid_time(old))

    accepted = {}
    for hid, items in results.items():
        for item in items:
            key = (hid, item["skin_id"])
            if valid(key, item):
                accepted[key] = item
            else:
                audit.failed.add(key)

    pending = (previous.keys() - accepted.keys()) | audit.failed
    if pending and not interrupted and not audit.restricted and len(pending) <= MAX_RECHECK_SLOTS:
        print(f"正在单独复核 {len(pending)} 个异常或缺失格子……")

        def verify(key):
            try:
                return check_skin(*key, fresh=True, audit=audit)
            except Exception:
                return None

        recovered = {}
        with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
            keys = sorted(pending)
            for key, item in zip(keys, pool.map(verify, keys)):
                if not item or item.get("failed"):
                    continue
                if item["exists"]:
                    if not valid(key, item):
                        continue
                    accepted[key] = item
                    hid, sid = key
                    if (sid == SKIN_START and hid not in audit.known
                            and key in audit.failed and not results.get(hid)):
                        recovered[hid] = item
                elif key in previous:
                    continue
                pending.discard(key)

        # 未知英雄的 00 曾失败。复核确认上线后，从 01 开始补齐主扫描和尾部，
        # 已确认的 00 不重复请求。复核期间限流或补扫未完成都不得报告为成功。
        if recovered:
            if audit.restricted:
                pending.update((hid, SKIN_START + 1) for hid in recovered)
            else:
                before = audit.failed.copy()
                extra, *_ = scan_with_python(len(recovered), audit, recovered, confirmed_first=recovered)
                pending.update(audit.failed - before)
                for hid, items in extra.items():
                    for item in items:
                        key = (hid, item["skin_id"])
                        if valid(key, item):
                            accepted[key] = item
                        else:
                            pending.add(key)

        # 若尾部连续两批请求失败，主扫描会提前返回。复核中找回新皮肤后，
        # 从当时的断点续探，不能把尚未请求的槽位当作连续 404。
        for hid, start in audit.tail_next.items():
            if audit.restricted or any(h == hid for h, _ in pending):
                continue
            last = max((sid for h, sid in accepted if h == hid), default=-1)
            for sid in range(start, MAX_DYNAMIC_SKIN + 1):
                if sid - last > TAIL_STOP_MISSES:
                    break
                key = (hid, sid)
                item = verify(key)
                if not item or item.get("failed") or (item["exists"] and not valid(key, item)):
                    pending.add(key)
                    break
                if item["exists"]:
                    accepted[key] = item
                    last = sid

    # 未确认新英雄的 00 槽前，不写入无法在工作台展示的孤立记录。
    results.clear()
    for (hid, sid), item in sorted(accepted.items()):
        if sid != SKIN_START and (hid, SKIN_START) not in previous and (hid, SKIN_START) not in accepted:
            pending.add((hid, SKIN_START))
            continue
        results.setdefault(hid, []).append(item)

    if audit.rate_limited:
        print("出现 HTTP 429 限流，已暂停补扫和海报下载，请稍后再试。")
    if audit.forbidden:
        print("出现 HTTP 403 访问受限，暂停补扫，请稍后再试。")
    if len(pending) > MAX_RECHECK_SLOTS:
        print("疑似大范围网络异常，本轮暂停补扫。")
    if pending:
        sample = "、".join(f"{hid:03d}/{sid:02d}" for hid, sid in sorted(pending)[:12])
        print(f"待核验 {len(pending)} 格（缺失、请求失败或时间异常），原值已保留：{sample}")
    return len(pending)


# 缓存只用于减少本地读表，网络仍然逐轮扫描全量编号和所有候选槽。
_CACHE_VERSION = 1


def _snapshot_path():
    return os.path.join(APP_DIR, "__pycache__", "hero_scan_snapshot.json")


def _workbook_hash():
    try:
        with open(EXCEL_FILE, "rb") as stream:
            return hashlib.sha256(stream.read()).hexdigest()
    except FileNotFoundError:
        return None


def _scan_signature(results):
    # 带上 ETag，指纹变化也要回到完整核验路径。
    records = sorted((hid, r["skin_id"], r["last_modified"], r.get("etag") or "")
                     for hid, items in results.items() for r in items)
    return hashlib.sha256(json.dumps(records, separators=(",", ":")).encode()).hexdigest()


def _cache_key():
    return [_CACHE_VERSION, HERO_START, HERO_END, SKIN_START, SKIN_END,
            MAX_DYNAMIC_SKIN, TAIL_STOP_MISSES]


def _read_snapshot(workbook_hash):
    if not workbook_hash:
        return None
    try:
        with open(_snapshot_path(), encoding="utf-8") as stream:
            envelope = json.load(stream)
        payload = envelope["data"]
        if hashlib.sha256(payload.encode()).hexdigest() != envelope["checksum"]:
            return None
        data = json.loads(payload)
        if data["key"] != _cache_key() or data["workbook"] != workbook_hash:
            return None
        maxima = {int(hid): sid for hid, sid in data["heroes"].items()}
        if (not maxima or not isinstance(data["scan"], str)
                or not all(HERO_START <= hid <= HERO_END and type(sid) is int
                           and SKIN_START <= sid <= MAX_DYNAMIC_SKIN for hid, sid in maxima.items())):
            return None
        return maxima, data["scan"]
    except (OSError, ValueError, KeyError, TypeError, AttributeError, RecursionError):
        return None


def _remember_scan(workbook_hash, results, rows, ws, time_cols):
    # 仅缓存已完整对账、英雄名已填妥的工作簿。保留每位英雄自己的探测上限。
    if not workbook_hash or not results:
        return
    maxima = {}
    for hid, items in results.items():
        row = rows.get(hid)
        if not row or not str(ws.cell(row, 2).value or "").strip():
            return
        slots = {r["skin_id"]: r["last_modified"] for r in items}
        if SKIN_START not in slots or any(sid not in time_cols or ws.cell(row, time_cols[sid]).value != lm
                                          for sid, lm in slots.items()):
            return
        maxima[hid] = max(slots)
    payload = json.dumps({"key": _cache_key(), "workbook": workbook_hash, "heroes": maxima,
                          "scan": _scan_signature(results)}, separators=(",", ":"))
    path = _snapshot_path()
    temp_path = None
    try:
        directory = os.path.dirname(path)
        os.makedirs(directory, exist_ok=True)
        with tempfile.NamedTemporaryFile(mode="w", dir=directory, delete=False, encoding="utf-8") as f:
            temp_path = f.name
            json.dump({"data": payload, "checksum": hashlib.sha256(payload.encode()).hexdigest()}, f)
        os.replace(temp_path, path)
    except OSError:
        # 缓存不可写时，下次仍可按普通方式扫描。
        if temp_path:
            try:
                os.remove(temp_path)
            except OSError:
                pass


def _refresh_local_posters(updates, defer=False):
    if _refresh_posters is None:
        return 0
    count = _refresh_posters(updates, defer=defer)
    if count:
        print(f"有 {count} 张海报待刷新，下次扫描或打开对应预览时重试。")
    return count


def _print_stats(skipped, new_heroes=0, auto_named=0, new_records=0, updated_records=0):
    print("=" * 70)
    print(f"更新完成！新增英雄 {new_heroes} · 自动填充英雄名 {auto_named} · 跳过空号英雄 {skipped}")
    print(f"新增 Last-Modified {new_records} · 更新 Last-Modified {updated_records}")
    print("=" * 70)


def main():

    print("=" * 70)
    print("王者荣耀 HeroOriginalPainting 增量扫描器")
    print("=" * 70)

    total_heroes = HERO_END - HERO_START + 1

    # ========================================================
    # 读表与扫描并行。只有需要填名时才访问官网，常规扫描无需等待英雄列表。
    # ========================================================

    initial_hash = _workbook_hash()
    snapshot = _read_snapshot(initial_hash)
    excel_holder = {}

    def _excel_loader():
        try:
            excel_holder["data"] = _load_or_create_excel()
        except Exception as exc:
            excel_holder["error"] = exc

    excel_thread = threading.Thread(
        target=_excel_loader,
        daemon=True,
    )
    if snapshot is None:
        excel_thread.start()

    # ========================================================
    # 引擎选择：有 hero_scan_cs.exe 就用 C#，
    # 没有 / 启动失败 / 零产出崩溃 自动退回 Python 多线程
    # ========================================================

    use_cs = os.path.exists(CS_EXE)
    cs_abnormal = False
    audit = ScanAudit()
    if snapshot is None:
        known_heroes = _quick_read_known_heroes(EXCEL_FILE, audit.ends)
    else:
        maxima, cached_signature = snapshot
        known_heroes = sorted(maxima)
        # 上轮已知的末槽后仍须核实 4 个空格。把必查的尾部并入首批，
        # 减少等待 00~19 整批完成后再单独请求的轮次。命中新图仍照常续探。
        audit.ends = {
            hid: min(MAX_DYNAMIC_SKIN, end + TAIL_STOP_MISSES)
            for hid, end in maxima.items() if end + TAIL_STOP_MISSES > SKIN_END
        }
    audit.known.update(known_heroes)

    print(
        f"扫描范围：{HERO_START:03d}~{HERO_END:03d} 号、"
        f"皮肤槽 {SKIN_START:02d}~{SKIN_END:02d} · "
        f"扫描引擎："
        + (
            f"C#（hero_scan_cs.exe，已知 {len(known_heroes)} 英雄零等待直出）"
            if use_cs and known_heroes
            else ("C#（hero_scan_cs.exe）" if use_cs else "Python 多线程")
        )
    )

    all_results = {}
    total_failed = 0
    scan_errors = 0
    skipped_heroes = 0
    interrupted = False
    completed = 0

    if use_cs:
        try:
            (
                all_results,
                total_failed,
                scan_errors,
                skipped_heroes,
                interrupted,
                completed,
                cs_rc,
            ) = scan_with_cs(total_heroes, known_heroes=known_heroes, audit=audit)

            if cs_rc not in (0, None) and not interrupted:
                if completed == 0:
                    use_cs = False
                    print("C# 引擎零结果异常退出，自动改用 Python 多线程方案。")
                else:
                    cs_abnormal = True

        except OSError:
            use_cs = False
            print("C# 引擎启动失败，改用 Python 多线程方案。")

    if not use_cs:
        audit = ScanAudit(audit.ends)
        audit.known.update(known_heroes)
        (
            all_results,
            total_failed,
            scan_errors,
            skipped_heroes,
            interrupted,
            completed,
        ) = scan_with_python(total_heroes, audit)

    # 这个换行不能删：进度行用 \r 刷新、末尾没有换行，
    # 少了它下一段文字会和进度文本粘成一行、被当成进度吞掉
    print()

    complete = (not (total_failed or scan_errors or interrupted or cs_abnormal
                     or audit.failed or audit.restricted)
                and completed == total_heroes
                and audit.seen == set(range(HERO_START, HERO_END + 1)))
    if snapshot is not None:
        if (complete and _scan_signature(all_results) == cached_signature
                and _workbook_hash() == initial_hash):
            print("全量扫描与本地记录一致，数据无变化，跳过写入 Excel。")
            poster_failures = _refresh_local_posters({})
            _print_stats(skipped_heroes)
            if poster_failures:
                sys.exit(2)
            return
        _excel_loader()
    else:
        excel_thread.join()

    if _workbook_hash() != initial_hash:
        print("扫描期间 Excel 已在其他窗口修改，已保留最新文件，请重新扫描。")
        sys.exit(1)

    if "error" in excel_holder:
        print(f"读取 Excel 失败，未写入任何变更：{excel_holder['error']}")
        sys.exit(1)

    (
        wb,
        ws,
        excel_existed,
        schema_migrated,
        skin_name_columns,
        skin_quality_columns,
        last_modified_columns,
        hero_rows,
    ) = excel_holder["data"]

    if excel_existed:
        print(
            f"发现已有 Excel：{EXCEL_FILE}"
            f"（已有 {len(hero_rows)} 行记录），已有数据将被保留。"
        )
    else:
        print("没有找到 Excel，正在创建新的文件……")

    missing = set(range(HERO_START, HERO_END + 1)) - audit.seen
    bad_count = completed != len(audit.seen)
    if missing and len(missing) <= MAX_MISSING_HEROES and not interrupted and not audit.restricted:
        print(f"正在补扫缺少结果的 {len(missing)} 个英雄编号……")
        extra, failures, errors, skipped, stopped, _ = scan_with_python(
            len(missing), audit, sorted(missing)
        )
        print()
        all_results.update(extra)
        total_failed += failures
        scan_errors += errors
        skipped_heroes += skipped
        interrupted = stopped
        missing -= audit.seen
    if missing or bad_count:
        scan_errors += len(missing) or 1
        print(f"初次扫描仅返回 {completed}/{total_heroes} 个编号，仍缺 {len(missing)} 个："
              + "、".join(f"{h:03d}" for h in sorted(missing)[:12]))
    unlocated = max(0, total_failed - len(audit.failed))
    total_failed = unlocated + _review_results(
        all_results, audit, ws, hero_rows, last_modified_columns, interrupted
    )
    if not total_failed and not scan_errors and not interrupted:
        skipped_heroes = len(audit.seen - all_results.keys())
    if interrupted:
        print(
            f"已手动中断：本次只扫完 {completed}/{total_heroes} 个英雄，"
            "已扫完的部分会照常保存，建议之后完整重跑一次。"
        )
    else:
        print("扫描存在未确认项，仅保存有效结果。" if total_failed or scan_errors or cs_abnormal
              else "扫描完成，开始更新 Excel……")

    # ========================================================
    # 更新 Excel
    # ========================================================

    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    cell_fill = PatternFill(fill_type="solid", fgColor="E2F0D9")

    new_heroes = 0
    new_records = 0
    updated_records = 0
    healed_cells = 0

    # 动态补充超出 SKIN_END 的表头列（配合尾部自适应续探，突破 19 槽上限）
    max_found_skin = max(
        (r["skin_id"] for res in all_results.values() for r in res),
        default=SKIN_END,
    )
    max_table_skin = max(
        SKIN_END,
        max_found_skin,
        max(skin_name_columns, default=SKIN_END),
        max(last_modified_columns, default=SKIN_END),
    )
    added_slot_cols = 1 if schema_migrated else 0

    if max_table_skin > max(last_modified_columns, default=SKIN_START):
        (
            ws,
            expanded,
            skin_name_columns,
            skin_quality_columns,
            last_modified_columns,
        ) = ensure_slot_columns_ordered(wb, ws, max_table_skin)
        if expanded:
            added_slot_cols += 1

    # 记录变更明细，汇总输出并用于同步已更新的本地海报
    added_items = []
    updated_items = []
    poster_updates = {}
    counted_new_heroes = set()

    for hero_id in sorted(all_results):

        results = all_results[hero_id]

        if hero_id in hero_rows:
            row = hero_rows[hero_id]
        else:
            row = ws.max_row + 1
            ws.cell(row=row, column=1, value=hero_id)
            ws.cell(row=row, column=2, value="")
            hero_rows[hero_id] = row
            new_heroes += 1
            counted_new_heroes.add(hero_id)

        # 统计同英雄不同槽位是否共享同一 ETag（如 CDN 重复上传同张原画）
        etag_to_sids = {}
        for _r in results:
            _et = _r.get("etag") or ""
            if len(_et) == 40:
                etag_to_sids.setdefault(_et, []).append(_r["skin_id"])

        for result in results:

            skin_id = result["skin_id"]
            last_modified = result["last_modified"]
            server_etag = result.get("etag") or ""
            dup_sids = [
                s for s in etag_to_sids.get(server_etag, [])
                if s != skin_id
            ] if server_etag else []

            if skin_id not in skin_name_columns or skin_id not in last_modified_columns:
                continue

            name_col = skin_name_columns[skin_id]
            time_col = last_modified_columns[skin_id]

            # 皮肤名：绝对不覆盖已有内容
            skin_name = ws.cell(row=row, column=name_col).value
            has_skin_name = skin_name is not None and str(skin_name).strip() != ""

            old_time = ws.cell(row=row, column=time_col).value

            # Last-Modified：以服务器最新值为准；非字符串单元格也强制自愈为文本
            if last_modified:
                old_time_str = str(old_time).strip() if old_time is not None else ""
                new_time_str = str(last_modified).strip()
                time_changed = old_time_str != new_time_str
                needs_type_heal = old_time is not None and not isinstance(old_time, str)

                if time_changed or needs_type_heal:
                    time_cell = ws.cell(
                        row=row,
                        column=time_col,
                        value=new_time_str,
                    )
                    time_cell.number_format = "@"
                    if not time_changed:
                        healed_cells += 1

                if time_changed:
                    name_cell = ws.cell(row=row, column=name_col)
                    time_cell.fill = cell_fill
                    name_cell.fill = cell_fill

                    is_new = old_time_str == ""
                    same_content = (
                        not is_new
                        and _local_poster_matches_etag(hero_id, skin_id, server_etag)
                    )

                    qual_col = skin_quality_columns.get(skin_id)
                    old_qual_str = ""
                    if qual_col is not None:
                        qual_cell = ws.cell(row=row, column=qual_col)
                        if qual_cell.value is not None:
                            old_qual_str = str(qual_cell.value).strip()
                        # 仅当原画实际内容发生变化（ETag 与本地海报 SHA-1 不一致）时才清空品质；
                        # 若仅 CDN 刷新时间戳但原画字节完全一致，保留原有皮肤品质防误清
                        if not same_content and qual_cell.value is not None and str(qual_cell.value).strip() != "":
                            qual_cell.value = None
                        qual_cell.fill = cell_fill

                    if is_new:
                        new_records += 1
                        if skin_id == SKIN_START:
                            _reveal_active_hero(ws, row, time_col)
                        if skin_id == SKIN_START and hero_id not in counted_new_heroes:
                            new_heroes += 1
                            counted_new_heroes.add(hero_id)
                        added_items.append((hero_id, row, skin_id, new_time_str, dup_sids))
                    else:
                        if not same_content:
                            poster_updates[hero_id, skin_id] = server_etag
                        updated_records += 1
                        updated_items.append((
                            hero_id,
                            row,
                            skin_id,
                            old_time_str,
                            new_time_str,
                            has_skin_name,
                            str(skin_name).strip() if has_skin_name else "",
                            old_qual_str,
                            same_content,
                            dup_sids,
                        ))

    # ========================================================
    # 英雄名自动填充（官网英雄列表）
    # 只填空格、只填有 00 槽资源的真实英雄行，已有名字绝不碰
    # ========================================================

    auto_named = 0

    first_time_col = last_modified_columns.get(SKIN_START)
    missing_names = [
        (hid, row) for hid, row in hero_rows.items()
        if first_time_col is not None and ws.cell(row, first_time_col).value
        and not str(ws.cell(row, 2).value or "").strip()
    ]
    if missing_names and not interrupted and not audit.restricted:
        official_names = fetch_official_hero_names()
        for hid, row in missing_names:
            official_name = official_names.get(hid)
            if official_name:
                name_cell = ws.cell(row, 2)
                name_cell.value = official_name
                name_cell.data_type = "s"
                name_cell.fill = cell_fill
                auto_named += 1

    # ========================================================
    # 保存（仅在有变化或新建时设置样式并原子写入）
    # ========================================================

    has_changes = bool(
        new_heroes
        or new_records
        or updated_records
        or healed_cells
        or auto_named
        or added_slot_cols
    )

    final_hash = initial_hash
    if has_changes or not excel_existed:

        header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
        header_font = Font(bold=True)
        header_align = Alignment(horizontal="center", vertical="center")

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align

        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 15

        for skin_id in range(SKIN_START, max_table_skin + 1):
            name_col = skin_name_columns[skin_id]
            time_col = last_modified_columns[skin_id]
            ws.column_dimensions[get_column_letter(name_col)].width = 18
            qual_col = skin_quality_columns.get(skin_id)
            if qual_col is not None:
                ws.column_dimensions[get_column_letter(qual_col)].width = 12
            ws.column_dimensions[get_column_letter(time_col)].width = 22

        ws.freeze_panes = "C2"

        # 清除 Excel 文档属性中的最后修改者姓名，避免泄露本机系统/Office 用户名
        try:
            wb.properties.creator = "openpyxl"
            wb.properties.lastModifiedBy = ""
        except Exception:
            pass

        # 原子写入：先落临时文件再替换，避免写入中途被杀掉损坏原表
        with tempfile.NamedTemporaryFile(dir=os.path.dirname(EXCEL_FILE), delete=False) as temp:
            tmp_file = temp.name
        try:
            wb.save(tmp_file)
            with open(tmp_file, "rb") as saved:
                final_hash = hashlib.sha256(saved.read()).hexdigest()
            if _workbook_hash() != initial_hash:
                raise RuntimeError("扫描期间 Excel 已变化，已保留最新文件，请重新扫描。")
            os.replace(tmp_file, EXCEL_FILE)
        except Exception:
            try:
                if os.path.exists(tmp_file):
                    os.remove(tmp_file)
            except OSError:
                pass
            raise
    else:
        if total_failed or scan_errors or cs_abnormal or interrupted:
            print("未发现可写入的变更，保留原表。")
        else:
            print("数据无变化，跳过写入 Excel。")

    # ========================================================
    # 变更明细 & 已命名皮肤海报更新同步
    # ========================================================

    def _hero_label(hid, r):
        nm = ws.cell(row=r, column=2).value
        nm_str = str(nm).strip() if nm else ""
        return f"{hid:03d} {nm_str}" if nm_str else f"{hid:03d}"

    if added_items:
        print("—— 本次新增格子 ——")
        for hid, r, sid, lm, dup_sids in added_items:
            dup_note = (
                f" [重复原画：与 {'/'.join(f'{s:02d}' for s in dup_sids)} 槽一致]"
                if dup_sids
                else ""
            )
            print(f"  [新增] {_hero_label(hid, r)} · {sid:02d}槽 ({lm}){dup_note}")

    if updated_items:
        print("—— 本次更新格子 ——")
        for hid, r, sid, old_lm, new_lm, has_name, sname, old_qual, same_content, dup_sids in updated_items:
            dup_note = (
                f" [重复原画：与 {'/'.join(f'{s:02d}' for s in dup_sids)} 槽一致]"
                if dup_sids
                else ""
            )
            if same_content:
                tag = f"（{sname}，原画未变，保留品质「{old_qual}」）" if (sname and old_qual) else "（原画未变，仅刷新时间）"
            elif sname and old_qual:
                tag = f"（{sname}，原品质「{old_qual}」已清空待重填）"
            elif sname:
                tag = f"（{sname}）"
            elif old_qual:
                tag = f"（原品质「{old_qual}」已清空待重填）"
            else:
                tag = ""
            print(f"  [更新] {_hero_label(hid, r)} · {sid:02d}槽{tag}：{old_lm} → {new_lm}{dup_note}")

    poster_failures = _refresh_local_posters(poster_updates, defer=bool(interrupted or audit.restricted))
    _print_stats(skipped_heroes, new_heroes, auto_named, new_records, updated_records)

    if max_found_skin > SKIN_END and added_slot_cols:
        print(
            f"动态扩展：已自动续探至 {max_found_skin:02d} 槽并补充表头列。"
        )

    has_errors = bool(total_failed or scan_errors or cs_abnormal or interrupted or audit.restricted)
    if (complete and not has_errors and not poster_failures
            and final_hash == _workbook_hash()):
        _remember_scan(final_hash, all_results, hero_rows, ws, last_modified_columns)


    if total_failed or scan_errors:
        print(
            f"注意：{total_failed} 个格子未确认，{scan_errors} 项编号或输出异常，建议稍后重试。"
        )

    print(
        f"Excel：{EXCEL_FILE}"
        "（已有皮肤名不会被修改；"
        "时间异常保留原值；确认同图仅刷新时间，其他更新清空品质并高亮）"
    )

    try:
        wb.close()
    except Exception:
        pass

    if has_errors:
        sys.exit(1)
    if poster_failures:
        sys.exit(2)


if __name__ == "__main__":

    main()
