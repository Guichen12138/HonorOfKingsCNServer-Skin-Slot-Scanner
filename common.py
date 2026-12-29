# -*- coding: utf-8 -*-
"""
hero_scan.py / skin_scan.py 共用的常量和小工具。

本文件必须和两个扫描脚本放在同一目录
（Python 会把脚本所在目录加进 sys.path，直接 import common 即可）。
"""

import json
import os


# ============================================================
# 路径
# ============================================================

# Excel 锚定到脚本所在目录：
# 从任何工作目录运行都能找到同一个文件，
# 不会在别处凭空新建一个空表
APP_DIR = os.path.dirname(os.path.abspath(__file__))

EXCEL_FILE = os.path.join(APP_DIR, "hero_skin_scan.xlsx")


# ============================================================
# 资源地址
# ============================================================

BASE_URL = "https://image.smoba.qq.com/Picture/HeroOriginalPainting/"
HERO_LIST_URL = "https://pvp.qq.com/web201605/js/herolist.json"

# 默认皮肤格子：00 ~ 19（扫描器会在临近上限时自动向后续探）
SKIN_START = 0
SKIN_END = 19
MAX_DYNAMIC_SKIN = 99  # 图片地址中的槽号为两位数字

# 非原皮（01+ 槽）可选的 8 档皮肤品质（00 原皮槽不设品质列）
SKIN_QUALITIES = (
    "珍品无双",
    "荣耀典藏",
    "无双",
    "珍品传说",
    "传说",
    "史诗",
    "勇者",
    "伴生",
)

def is_priority_hero_band(hero_id):

    """已知活跃英雄密集号段（LPT 关键路径调度时优先派发，不跳过其余号段）"""

    return (
        (100 <= hero_id <= 220)
        or (305 <= hero_id <= 320)
        or (500 <= hero_id <= 670)
    )


def skin_image_url(hero_id, skin_id):

    """英雄编号 + 皮肤格子 → 原画 jpg 地址"""

    return f"{BASE_URL}30{hero_id:03d}{skin_id:02d}.jpg"


# ============================================================
# 结束前暂停
# ============================================================

def pause(prompt="按回车退出..."):

    """
    脚本结束前的暂停。

    被 GUI 当子进程运行时（环境变量 SCAN_GUI=1）
    直接跳过——不用再点一次回车；
    直接双击运行时照常停住，避免窗口一闪而过。
    """

    if os.environ.get("SCAN_GUI") == "1":
        return

    try:
        input(prompt)
    except (EOFError, KeyboardInterrupt):
        pass


# ============================================================
# 表头解析（同时支持只读行元组与常规 Worksheet）
# ============================================================

def parse_header_row_full(header_row):

    """
    从第一行表头序列中解析 (skin_name_idx, skin_quality_idx, last_modified_idx)。

    三个都是 {皮肤格子: 0-based 列索引}，
    表头格式："{skin_id:02d}-皮肤名" / "{skin_id:02d}-皮肤品质" / "{skin_id:02d}-Last-Modified"
    （00 原皮槽无皮肤品质列）。
    """

    skin_name_idx = {}
    skin_quality_idx = {}
    last_modified_idx = {}

    fields = {"皮肤名": skin_name_idx, "皮肤品质": skin_quality_idx, "Last-Modified": last_modified_idx}
    for idx, val in enumerate(header_row):
        header = str(val or "").strip()
        number, _, name = header.partition("-")
        if name not in fields or not number.isdecimal():
            continue
        sid = int(number)
        if sid > MAX_DYNAMIC_SKIN:
            raise ValueError(f"表头槽号超出范围：{header}，请检查原表。")
        if name == "皮肤品质" and sid == SKIN_START:
            continue
        mapping = fields[name]
        if sid in mapping:
            raise ValueError(f"表头重复：{header}（第 {mapping[sid]+1} 和 {idx+1} 列），请检查原表。")
        mapping[sid] = idx

    return skin_name_idx, skin_quality_idx, last_modified_idx


def parse_header_row(header_row):

    """
    从第一行表头序列中解析 (skin_name_idx, last_modified_idx)。

    两个都是 {皮肤格子: 0-based 列索引}，
    表头格式："{skin_id:02d}-皮肤名" / "{skin_id:02d}-Last-Modified"
    """

    sn_idx, _, lm_idx = parse_header_row_full(header_row)
    return sn_idx, lm_idx


def parse_header_columns_full(ws):

    """
    扫描 Worksheet 第一行表头，返回 (skin_name_columns, skin_quality_columns, last_modified_columns)。

    三个都是 {皮肤格子: 1-based 列号}。
    """

    values = [
        ws.cell(row=1, column=col).value
        for col in range(1, ws.max_column + 1)
    ]
    sn_idx, sq_idx, lm_idx = parse_header_row_full(values)

    return (
        {sid: idx + 1 for sid, idx in sn_idx.items()},
        {sid: idx + 1 for sid, idx in sq_idx.items()},
        {sid: idx + 1 for sid, idx in lm_idx.items()},
    )


def parse_header_columns(ws):

    """
    扫描 Worksheet 第一行表头，返回 (skin_name_columns, last_modified_columns)。

    两个都是 {皮肤格子: 1-based 列号}。
    """

    sn_cols, _, lm_cols = parse_header_columns_full(ws)
    return sn_cols, lm_cols


def ensure_slot_columns_ordered(wb, ws, min_max_skin=SKIN_END):

    """
    确保工作表列顺序严格满足：
      英雄编号 | 英雄名字 | 00-皮肤名 | 00-Last-Modified |
      01-皮肤名 | 01-皮肤品质 | 01-Last-Modified | ...

    - 00 原皮槽不设皮肤品质列；
    - 若旧表尚无「XX-皮肤品质」列，会自动无损插入到「XX-皮肤名」右侧并完整保留原有数值、配色与文本格式；
    - 若已是新表结构且仅需在末尾扩充新槽位（如 20+ 槽），直接在末尾追加三元组列。

    返回：(ws, schema_changed, skin_name_cols, skin_quality_cols, last_modified_cols)
    """

    from copy import copy, deepcopy
    from openpyxl.utils.cell import get_column_letter, range_boundaries

    def extend_filter(sheet, old_width, new_width):
        if not sheet.auto_filter.ref:
            return
        left, top, right, bottom = range_boundaries(sheet.auto_filter.ref)
        if left == top == 1 and right == old_width and new_width > old_width:
            sheet.auto_filter.ref = f"A1:{get_column_letter(new_width)}{bottom}"

    ws.cell(row=1, column=1, value="英雄编号")
    ws.cell(row=1, column=2, value="英雄名字")

    sn_cols, sq_cols, lm_cols = parse_header_columns_full(ws)
    target_max = max(
        min_max_skin,
        max(sn_cols, default=SKIN_START),
        max(sq_cols, default=SKIN_START),
        max(lm_cols, default=SKIN_START),
    )

    desired = [
        ("fixed", 1, "英雄编号"),
        ("fixed", 2, "英雄名字"),
    ]
    for sid in range(SKIN_START, target_max + 1):
        desired.append(("name", sid, f"{sid:02d}-皮肤名"))
        if sid > SKIN_START:
            desired.append(("qual", sid, f"{sid:02d}-皮肤品质"))
        desired.append(("lm", sid, f"{sid:02d}-Last-Modified"))

    cur_max_col = ws.max_column
    cur_headers = [
        str(ws.cell(row=1, column=c).value or "").strip()
        for c in range(1, cur_max_col + 1)
    ]
    desired_headers = [h for _, _, h in desired]

    # 1) 完全匹配：零拷贝直接返回
    if cur_headers == desired_headers:
        return ws, False, sn_cols, sq_cols, lm_cols

    # 2) 前缀完全匹配（已迁移过的新表向后动态扩充 20+ 槽）：仅在末尾追加新列
    if (
        len(cur_headers) < len(desired_headers)
        and cur_headers == desired_headers[: len(cur_headers)]
    ):
        for col_idx in range(len(cur_headers) + 1, len(desired_headers) + 1):
            kind, sid, hdr = desired[col_idx - 1]
            ws.cell(row=1, column=col_idx, value=hdr)
            if kind == "name":
                sn_cols[sid] = col_idx
            elif kind == "qual":
                sq_cols[sid] = col_idx
            elif kind == "lm":
                lm_cols[sid] = col_idx
        extend_filter(ws, cur_max_col, len(desired))
        return ws, True, sn_cols, sq_cols, lm_cols

    # 3) 旧表无损迁移重排：把 01+ 的「XX-皮肤品质」列精准插到「XX-皮肤名」与「XX-Last-Modified」之间
    old_title = ws.title
    position = wb.index(ws)
    was_active = wb.active is ws
    new_ws = wb.create_sheet(title="_migrating_skins", index=position)

    # 找旧列映射：(kind, key) -> 旧 1-based 列号，以及未知附加列（若有则保留在末尾）
    known_old_cols = {1, 2} | set(sn_cols.values()) | set(sq_cols.values()) | set(lm_cols.values())
    extra_old_cols = [
        c for c in range(1, cur_max_col + 1)
        if c not in known_old_cols and cur_headers[c - 1] != ""
    ]

    col_plan = []
    new_sn_cols = {}
    new_sq_cols = {}
    new_lm_cols = {}

    for new_c, (kind, key, hdr) in enumerate(desired, start=1):
        if kind == "fixed":
            old_c = key
        elif kind == "name":
            old_c = sn_cols.get(key)
            new_sn_cols[key] = new_c
        elif kind == "qual":
            old_c = sq_cols.get(key)
            new_sq_cols[key] = new_c
        else:
            old_c = lm_cols.get(key)
            new_lm_cols[key] = new_c
        col_plan.append((new_c, old_c, hdr))

    base_len = len(col_plan)
    for offset, old_c in enumerate(extra_old_cols, start=1):
        col_plan.append((base_len + offset, old_c, cur_headers[old_c - 1]))

    # 逐行搬移数据与单元格样式
    header_ref_cell = ws.cell(row=1, column=3) if cur_max_col >= 3 else ws.cell(row=1, column=1)
    max_r = ws.max_row

    for new_c, old_c, hdr in col_plan:
        dst_h = new_ws.cell(row=1, column=new_c, value=hdr)
        src_h = ws.cell(row=1, column=old_c) if old_c else header_ref_cell
        if src_h.has_style:
            dst_h._style = copy(src_h._style)

    for r in range(2, max_r + 1):
        for new_c, old_c, _ in col_plan:
            if not old_c:
                continue
            src = ws.cell(row=r, column=old_c)
            if src.value is None and not src.has_style:
                continue
            dst = new_ws.cell(row=r, column=new_c, value=src.value)
            if src.has_style:
                dst._style = copy(src._style)

    # 旧表重排也要保留行的隐藏状态和筛选。筛选列编号相对于筛选区域起始列。
    for row_id, dims in ws.row_dimensions.items():
        new_ws.row_dimensions[row_id] = copy(dims)
        new_ws.row_dimensions[row_id].parent = new_ws
    new_ws.freeze_panes = ws.freeze_panes or "C2"
    if ws.auto_filter.ref:
        old_to_new = {old: new for new, old, _ in col_plan if old}
        left, top, right, bottom = range_boundaries(ws.auto_filter.ref)
        if left in old_to_new and right in old_to_new:
            start = old_to_new[left]
            end = len(col_plan) if right == cur_max_col else old_to_new[right]
            new_ws.auto_filter = deepcopy(ws.auto_filter)
            new_ws.auto_filter.ref = f"{get_column_letter(start)}{top}:{get_column_letter(end)}{bottom}"
            for col in new_ws.auto_filter.filterColumn:
                if left + col.colId not in old_to_new:
                    raise ValueError("原表筛选列无法对应，已停止转换。")
                col.colId = old_to_new[left + col.colId] - start
    wb.remove(ws)
    new_ws.title = old_title
    if was_active:
        wb.active = new_ws

    return new_ws, True, new_sn_cols, new_sq_cols, new_lm_cols


# ============================================================
# 皮肤名归一化 & 官网英雄/皮肤列表获取（标准库实现，无额外依赖）
# ============================================================

def norm_skin_name(name):

    """归一化皮肤名用于差集比对（忽略不同中点符号与空格差异）"""

    s = str(name).strip()
    for ch in ("·", "●", "•", "・", "-", " ", "\u3000"):
        s = s.replace(ch, "")
    return s


def fetch_herolist_data(timeout=8):

    """拉取官网 herolist.json 并自动处理 UTF-8/GBK 编码，失败时抛出异常"""

    # 只有实际缺少名称时才需要官网 HTTP 客户端，日常扫描和保存无需加载。
    import urllib.request
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    req = urllib.request.Request(
        HERO_LIST_URL,
        headers={"User-Agent": "Mozilla/5.0"},
    )
    with opener.open(req, timeout=timeout) as resp:
        content = resp.read()

    try:
        return json.loads(content.decode("utf-8-sig"))
    except UnicodeDecodeError:
        return json.loads(content.decode("gbk"))


def fetch_official_hero_names(timeout=10, warn_on_error=True):

    """
    拉官网英雄列表，返回 {英雄编号: 官方英雄名}。
    任何失败均返回空 dict，不影响扫描主流程。
    """

    try:
        data = fetch_herolist_data(timeout=timeout)
        names = {}
        for item in data:
            try:
                names[int(item["ename"])] = str(item["cname"]).strip()
            except (KeyError, TypeError, ValueError):
                continue
        return names
    except Exception as exc:
        if warn_on_error:
            print(
                f"官网英雄列表获取失败，"
                f"本次跳过英雄名自动填充：{exc}"
            )
        return {}


def fetch_official_skin_names(timeout=8):

    """
    拉官网 herolist.json 的皮肤名列表，返回 {英雄编号: [皮肤名, ...]}。
    仅在存在未命名皮肤时作为人工填名参考，失败返回空 dict。
    """

    try:
        data = fetch_herolist_data(timeout=timeout)
        result = {}
        for item in data:
            try:
                hid = int(item["ename"])
                raw = str(item.get("skin_name") or "").strip()
                if not raw:
                    continue
                names = [s.strip() for s in raw.split("|") if s.strip()]
                if names:
                    result[hid] = names
            except (KeyError, TypeError, ValueError):
                continue
        return result
    except Exception:
        return {}
