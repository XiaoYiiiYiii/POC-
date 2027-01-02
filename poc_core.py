# -*- coding: utf-8 -*-
"""POC 出入库助手 — 核心解析模块（只读表，不碰 POC）。

方向：
  outbound            领用出库（I 列件数>0）
  inbound_purchase    采购入库（G 列件数>0，非转入）
  inbound_transfer    其他入库·调拨转入（G 列件数>0，备注含“转入”）
"""
import csv
import difflib
import json
import os
import re
import shutil
import time
import unicodedata
import datetime

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))

# 真实配置统一放 data/ ，缺失时从 config.example/ 模板自动生成（见 poc_paths.py）
try:
    from poc_paths import cfg as _cfg_path
except Exception:  # 极端情况下退回旧行为
    def _cfg_path(name, create=True):
        return os.path.join(HERE, name)

DEFAULT_CFG = _cfg_path("poc_outbound_config.json")

DIRECTIONS = {
    "inbound_mixed": "采购+调拨入库（合并·默认）",
    "all": "全部出入库",
    "outbound": "领用出库",
    "inbound_purchase": "采购入库",
    "inbound_transfer": "调拨入库(转入)",
}

# 行 kind → 方向标题（清单归属列 / 混合导出用）
KIND_TITLE = {
    "领用": "领用出库",
    "转出": "领用出库(转出)",
    "purchase": "采购入库",
    "transfer": "调拨入库(转入)",
}
SKIP_BRANDS = ("合计", "玻璃厂总合计", "制表", "总计")

# A 列里夹着的口语/临时备忘（不是厂家名）。命中后品牌沿用上一个有效厂家，
# 这段文字并入备注，避免把“暂时不啦了 / 下周二 / 不要拉了”当成品牌。
ORAL_BRAND_KEYWORDS = [
    "不啦", "不拉", "不要", "拉给", "拉去", "拉回", "下周",
    "周一", "周二", "周三", "周四", "周五", "暂时", "暂不",
    "待定", "外仓", "看看", "再定",
]

# 备注词库：品牌格命中这些词的文字要剥离到备注列，不作为品牌。
# 命中「停供/取消」类词的，行标记为「不入库-待确认」，不自动剔除也不自动开单。
BRAND_REMARK_KEYWORDS = [
    "不送了", "不送", "停送", "停供", "停", "缺货", "暂无", "待定", "取消", "暂不",
]
BRAND_STOP_KEYWORDS = ["不送", "停送", "停供", "停", "取消", "缺货", "暂无"]


def brand_whitelist(cfg: dict = None) -> list:
    """品牌白名单：supplier_map 键 + red_group 关键词 + 配置里可维护的 brand_whitelist。
    品牌格内容只有命中白名单才直接采用为品牌。"""
    cfg = cfg or {}
    wl = set()
    wl.update((cfg.get("supplier_map") or {}).keys())
    wl.update((cfg.get("red_group") or {}).get("keywords") or [])
    wl.update(cfg.get("brand_whitelist") or [])
    return sorted({str(w).strip() for w in wl if w and str(w).strip()}, key=len, reverse=True)


def brand_remark_keywords(cfg: dict = None) -> list:
    """备注词库：默认 + 配置可扩充。命中即剥离到备注列。"""
    kws = list(BRAND_REMARK_KEYWORDS) + list((cfg or {}).get("brand_remark_keywords") or [])
    return [str(k).strip() for k in kws if k and str(k).strip()]


def brand_stop_keywords(cfg: dict = None) -> list:
    """停供/取消类词：命中标记「不入库-待确认」。"""
    kws = list(BRAND_STOP_KEYWORDS) + list((cfg or {}).get("brand_stop_keywords") or [])
    return [str(k).strip() for k in kws if k and str(k).strip()]


# ==================== 品牌精确校验 / 候选（只校验提示，绝不静默替换） ====================
def norm_brand_key(text) -> str:
    """品牌比对键：仅做全半角/空白/大小写归一，不做字形改写。"""
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    s = re.sub(r"\s+", "", s)
    s = s.replace("（", "(").replace("）", ")")
    return s.casefold()


def resolve_brand_exact(raw: str, cfg: dict = None, extra_whitelist=None):
    """全字符串精确匹配白名单 / 用户维护别名表。
    返回 (最终品牌, match_kind)：match_kind ∈ {'whitelist','alias',''}。
    精确白名单优先于别名（如「华亚星海」本身是白名单品牌，不被别名改写成「星海」）。
    未知品牌绝不在此处替换，返回 (None, '')，由调用方标「品牌待确认」。"""
    key = norm_brand_key(raw)
    if not key:
        return None, ""
    entries = list(brand_whitelist(cfg or {}))
    entries += [str(w).strip() for w in (extra_whitelist or []) if str(w or "").strip()]
    wl_map = {}
    for w in entries:
        k = norm_brand_key(w)
        if k and k not in wl_map:
            wl_map[k] = str(w).strip()
    if key in wl_map:
        return wl_map[key], "whitelist"
    # 别名表由用户维护：仅做精确键匹配，禁止程序自行扩充
    alias = (cfg or {}).get("brand_alias") or {}
    for k, v in alias.items():
        if norm_brand_key(k) == key and str(v or "").strip():
            return str(v).strip(), "alias"
    # 红字组是用户维护的明确归类规则（如 石化聚合物/恒逸高新/海宁恒逸 → 统一入恒逸稳）：
    # 含配置关键词即确认归属恒逸，不弹窗、不猜字形；品牌原文保留，供应商由 supplier_for 统一映射。
    red = (cfg or {}).get("red_group") or {}
    for kw in red.get("keywords") or []:
        k = norm_brand_key(kw)
        if k and k in key:
            sup = str(red.get("supplier") or "恒逸  稳").strip()
            return str(raw or "").strip(), f"red_group:{sup}"
    return None, ""


def _edit_distance(a: str, b: str) -> int:
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def brand_similar_candidates(raw: str, whitelist, max_candidates: int = 5):
    """相似品牌只出候选、绝不自动采用。
    阈值从紧：同首字符、长度差≤1、编辑距离≤1 且相似度≥0.5（如 恒通↔恒腾、恒通↔恒超）。"""
    key = norm_brand_key(raw)
    if not key:
        return []
    out = []
    seen = set()
    for w in whitelist or []:
        disp = str(w or "").strip()
        wk = norm_brand_key(disp)
        if not wk or wk == key or wk in seen:
            continue
        if key[0] != wk[0] or abs(len(key) - len(wk)) > 1:
            continue
        dist = _edit_distance(key, wk)
        if dist > 1:
            continue
        ratio = difflib.SequenceMatcher(None, key, wk).ratio()
        if ratio < 0.5:
            continue
        seen.add(wk)
        out.append((ratio, -dist, disp))
    out.sort(key=lambda t: (-t[0], -t[1], len(t[2]), t[2]))
    return [w for _, _, w in out[:max_candidates]]


def is_oral_brand(text: str, cfg: dict = None) -> bool:
    """判断 A 列内容是不是口语备忘而非厂家名。"""
    if not text:
        return False
    kws = list(ORAL_BRAND_KEYWORDS)
    if cfg:
        kws += cfg.get("oral_brand_keywords", [])
    return any(k in text for k in kws)


def _join_remark(oral: str, remark: str) -> str:
    """口语备忘拼到备注前面。"""
    if oral:
        return (oral + "；" + remark).strip("；").strip()
    return remark


def col_letter_to_index(letter: str) -> int:
    n = 0
    for ch in letter.upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def to_number(v):
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if s == "" or s.startswith("#"):
            return None
        try:
            return float(s)
        except ValueError:
            return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def load_config(path: str = DEFAULT_CFG) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    # 供应商映射有两份：配置内嵌的 supplier_map（界面归属用）和 poc_supplier_map.json（录单选参照用）。
    # 统一合并，避免只改了一份导致「归属显示待核实、其实能正常录单」。
    try:
        with open(_cfg_path("poc_supplier_map.json"), "r", encoding="utf-8") as f:
            extra = (json.load(f) or {}).get("map") or {}
        merged = dict(extra)
        merged.update(cfg.get("supplier_map") or {})   # 配置里手填的优先
        cfg["supplier_map"] = merged
    except Exception:
        pass
    return cfg


def save_config(cfg: dict, path: str = DEFAULT_CFG):
    """把配置写回 JSON（保留 anchors/login 等全部段），路径与页签选择由此持久化。"""
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ---- POC 已有明细本地缓存（当天有效，避免每次启动重连 POC 逐条读取）----
DETAIL_CACHE = _cfg_path("poc_details_cache.json")


def _today_str() -> str:
    return datetime.date.today().strftime("%Y-%m-%d")


def load_details_cache(date: str = "") -> list:
    """读取指定业务日的 POC 已有明细缓存；跨天、无缓存或损坏时返回 []。"""
    try:
        if not os.path.exists(DETAIL_CACHE):
            return []
        with open(DETAIL_CACHE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if data.get("date") != (date or _today_str()):
            return []
        return data.get("details") or []
    except Exception:
        return []


def save_details_cache(details: list, date: str = ""):
    """把指定业务日的 POC 已有明细落盘；下次启动直接复用，不再重连 POC 读取。"""
    try:
        data = {
            "date": date or _today_str(),
            "saved_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "details": details or [],
        }
        with open(DETAIL_CACHE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def details_cache_meta():
    """返回缓存 (date, saved_at)，供界面提示缓存时间；无缓存返回 (None, None)。"""
    try:
        if not os.path.exists(DETAIL_CACHE):
            return None, None
        with open(DETAIL_CACHE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data.get("date"), data.get("saved_at")
    except Exception:
        return None, None


def _candidate_dirs(cfg: dict) -> list:
    """回退候选目录：配置文件所在目录、下载目录、常见本地副本目录。"""
    dirs = []
    p = (cfg.get("excel_path") or "").strip()
    if os.path.isdir(p):
        dirs.append(p)
    elif os.path.isdir(os.path.dirname(p)):
        dirs.append(os.path.dirname(p))
    dl = (cfg.get("download_dir") or "").strip()
    dirs.append(dl or os.path.join(os.path.expanduser("~"), "Downloads"))
    dirs.append(r"E:\桌面\文件")
    wd = os.path.join(os.path.expanduser("~"), "WPSDrive")
    if os.path.isdir(wd):
        dirs.append(wd)
    # 助手自动下载的云端最新副本缓存：按修改时间参与“最新可读副本”竞争；
    # 本地 WPS 同步文件一旦更新得更晚会自动胜出，不会被旧缓存钉死。
    try:
        ccd = cloud_cache_dir(create=False)
        if os.path.isdir(ccd):
            dirs.append(ccd)
    except Exception:
        pass
    seen, out = set(), []
    for d in dirs:
        if d and os.path.isdir(d) and d not in seen:
            seen.add(d)
            out.append(d)
    return out


# ---------------------------------------------------------------- 云盘临时文件 / 占用重试
class CloudFileBusyError(IOError):
    """云盘/同步目录文件被占用或仍在下载（.part 临时文件 / WinError 5 / WinError 32），
    重试耗尽后抛出；由界面转成状态栏提示，不弹阻塞式错误框。"""


CLOUD_RETRY_TIMES = 5        # 读到 .part 或拒绝访问：等待 2 秒重试，最多 5 次
CLOUD_RETRY_WAIT = 2.0


def is_part_path(path) -> bool:
    """是否为下载/复制中的临时文件（~$ 锁文件、*.part、*.part.xlsx、*.xlsx.part.xlsx）。"""
    fn = os.path.basename(str(path or "")).lower()
    if not fn:
        return False
    if fn.startswith("~$"):
        return True
    return ".part" in fn


def formal_source_path(path) -> str:
    """把被污染成 xxx.xlsx.part.xlsx 的路径还原成正式文件名 xxx.xlsx（只用于显示/清洗配置）。"""
    p = str(path or "")
    d, fn = os.path.split(p)
    low = fn.lower()
    while True:
        if low.endswith(".part.xlsx"):
            fn = fn[:-len(".part.xlsx")]
        elif low.endswith(".part"):
            fn = fn[:-len(".part")]
        else:
            break
        low = fn.lower()
    if not fn:
        return p
    return os.path.join(d, fn) if d else fn


def is_transient_fs_error(e) -> bool:
    """云盘/同步文件夹被占用、拒绝访问类瞬时错误（WinError 5/32/33 或 PermissionError）。"""
    if isinstance(e, CloudFileBusyError):
        return True
    if isinstance(e, PermissionError):
        return True
    we = getattr(e, "winerror", None)
    if we in (5, 32, 33):
        return True
    en = getattr(e, "errno", None)
    return en in (13, 16, 26)       # EACCES / EBUSY / ETXTBSY


def _find_part_files(cfg: dict) -> list:
    """候选目录里是否存在 .part 临时文件（说明云盘/同步正在下载新版本）。"""
    pat = (cfg.get("excel_name_pattern") or "库存报表").strip()
    out = []
    try:
        dirs = list(_candidate_dirs(cfg))
        if os.path.isdir(cfg.get("excel_path") or ""):
            dirs.append(cfg["excel_path"])
        for d in set(dirs):
            if not d or not os.path.isdir(d):
                continue
            for fn in os.listdir(d):
                if ".part" in fn.lower() and (not pat or pat in fn):
                    out.append(os.path.join(d, fn))
    except Exception:
        pass
    return out


def _replace_with_retry(src: str, dst: str, tries: int = CLOUD_RETRY_TIMES, wait: float = 1.0) -> None:
    """os.replace 被占用/拒绝访问时短眠重试；仍失败抛出 CloudFileBusyError。"""
    last = None
    for i in range(max(1, int(tries))):
        try:
            os.replace(src, dst)
            return
        except Exception as e:
            if not is_transient_fs_error(e):
                raise
            last = e
            time.sleep(wait)
    raise CloudFileBusyError(f"目标文件被占用，替换失败（重试 {tries} 次）：{dst}（{last}）")


def _probe_sheets(path: str, allow_part: bool = False):
    """只读试打开，返回页签名列表；不可读（占位/锁文件/损坏）返回 None。
    allow_part=True 仅供本模块下载/复制临时文件自检使用；正式数据源候选一律排除 .part。"""
    bn = os.path.basename(path)
    if bn.startswith("~$"):
        return None
    if not allow_part and is_part_path(path):
        return None
    # 实体预检：WPS 云盘按需下载的占位文件头不是 PK，且读取时会抛"云操作不成功"，
    # 先在 openpyxl 之前用文件头排除，避免触发云下载异常、拖慢扫描。
    try:
        with open(path, "rb") as f:
            head = f.read(4)
        if head[:2] != b"PK":
            return None
    except Exception:
        return None
    try:
        if allow_part and not str(path).lower().endswith((".xlsx", ".xlsm")):
            # .part 临时文件扩展名不是 xlsx，openpyxl 按扩展名校验会拒绝，改用文件对象打开
            with open(path, "rb") as fh:
                wb = openpyxl.load_workbook(fh, read_only=True)
                names = list(wb.sheetnames)
                wb.close()
                return names
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names
    except Exception:
        return None


def _latest_readable(cfg: dict, want_sheet: str = None):
    """在候选目录找名称含关键词、可读、（可选）含目标页签的最新副本。

    主目录（配置里的 excel_path 目录）优先：主目录内有可读副本时先返回主目录，
    找不到再回退其他候选目录（下载目录 / 云盘缓存等），避免同时间戳时取到别处副本。
    """
    pat = (cfg.get("excel_name_pattern") or "库存报表").strip()
    exts = (".xlsx", ".xlsm")
    main = (cfg.get("excel_path") or "").strip()
    main_dir = main if os.path.isdir(main) else ""

    def _collect(dirs):
        out = []
        for d in dirs:
            if not d or not os.path.isdir(d):
                continue
            for root, _dirs, files in os.walk(d):
                for fn in files:
                    if is_part_path(fn):
                        continue        # 下载/复制中的 .part 临时文件绝不作为数据源候选
                    if os.path.splitext(fn)[1].lower() in exts and (not pat or pat in fn):
                        out.append(os.path.join(root, fn))
        return out

    main_cands = _collect([main_dir]) if main_dir else []
    other_cands = _collect([d for d in _candidate_dirs(cfg) if d != main_dir])

    def _first(cands):
        cands = sorted(set(cands), key=lambda f: os.path.getmtime(f), reverse=True)
        if want_sheet and want_sheet.strip():
            w = want_sheet.strip()
            for f in cands:
                names = _probe_sheets(f)
                if names and any(s.strip() == w for s in names):
                    return f
        for f in cands:
            if _probe_sheets(f):
                return f
        return None

    # 全部候选目录（本地同步文件夹 / WPSDrive 云盘缓存 / 下载目录）混合按
    # 修改时间倒序取首个可读实体。WPSDrive 缓存往往先于本地镜像拉到云端最新，
    # 不能把本地主目录硬钉死；占位/损坏副本由 _probe_sheets 头预检跳过。
    return _first(main_cands + other_cands)


def resolve_source_path(cfg: dict) -> str:
    """数据源路径：文件直读；目录/文件不可读时，回退候选目录最新可读副本。
    路径里带 .part 的一律还原为正式文件名（只允许读取改名完成的 xlsx）。"""
    p = (cfg.get("excel_path") or "").strip()
    if p and is_part_path(p):
        p = formal_source_path(p)
    want = cfg.get("sheet_name", "")
    if os.path.isdir(p):
        fb = _latest_readable(cfg, want)
        if fb:
            return fb
        raise FileNotFoundError(f"同步目录 {p} 下未找到可读的关键词表格")
    if p and os.path.exists(p):
        names = _probe_sheets(p)
        if names is not None:
            has_want = (not want) or any(s.strip() == want.strip() for s in names)
            if has_want:
                return p
            fb = _latest_readable(cfg, want)  # 旧副本缺目标页签，换最新副本
            if fb and os.path.abspath(fb) != os.path.abspath(p):
                return fb
            return p
        fb = _latest_readable(cfg, want)
        if fb:
            return fb
        raise FileNotFoundError(f"数据源不可读（云占位/损坏/锁文件），候选目录也无可读副本: {p}")
    fb = _latest_readable(cfg, want)
    if fb:
        return fb
    raise FileNotFoundError(f"数据源不存在: {p}")


def latest_downloaded(cfg: dict) -> str:
    """在全部候选目录内取名称含关键词、可读、最近修改的表格（云文档下载/同步后的副本）。

    不只看下载目录：实际最新表可能落在桌面同步目录、WPSDrive 等候选位置；
    候选目录内按修改时间倒序，逐个跳过不可读文件（占位/损坏/~$ 锁文件），返回首个可读副本。
    """
    pat = (cfg.get("excel_name_pattern") or "库存报表").strip()
    exts = (".xlsx", ".xlsm")
    cands = []
    for d in _candidate_dirs(cfg):
        if not os.path.isdir(d):
            continue
        for root, _dirs, files in os.walk(d):
            for fn in files:
                if is_part_path(fn):
                    continue
                if os.path.splitext(fn)[1].lower() in exts and (not pat or pat in fn):
                    cands.append(os.path.join(root, fn))
    if not cands:
        raise FileNotFoundError(f"候选目录未找到名称含 {pat!r} 的表格")
    cands = sorted(set(cands), key=lambda f: os.path.getmtime(f), reverse=True)
    for f in cands:
        if _probe_sheets(f):
            return f
    raise FileNotFoundError(f"候选目录里名称含 {pat!r} 的表格均不可读（占位/损坏/锁文件）")


def _cloud_sid(cfg: dict):
    """从分享链接解析金山文档分享码；不是 /l/ 链接返回空串。"""
    url = (cfg.get("cloud_url") or "").strip()
    m = re.search(r"/l/([A-Za-z0-9]+)", url)
    return m.group(1) if m else ""


def cloud_version(cfg: dict, timeout: int = 6):
    """匿名解析分享链接，返回云端文件版本 {fver, fsize, fname}；取不到返回 None。"""
    import urllib.request
    sid = _cloud_sid(cfg)
    if not sid:
        return None
    api = f"https://drive.kdocs.cn/api/v5/links/{sid}"
    try:
        req = urllib.request.Request(api, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            j = json.loads(resp.read().decode("utf-8"))
        fi = j.get("fileinfo") or {}
        return {"fver": fi.get("fver"), "fsize": fi.get("fsize"), "fname": fi.get("fname")}
    except Exception:
        return None


def cloud_cache_dir(create: bool = True) -> str:
    """本机云端最新副本缓存目录（放在 data/ 下，不覆盖 WPS 同步目录里的文件）。"""
    try:
        import poc_paths
        d = poc_paths.data_path("cloud_cache")
    except Exception:
        d = os.path.join(HERE, "data", "cloud_cache")
    if create:
        try:
            os.makedirs(d, exist_ok=True)
        except Exception:
            pass
    return d


# ---------- 本地临时副本（E 盘，按源文件修改时间+大小决定是否重新复制） ----------
DEFAULT_LOCAL_COPY_DIR = r"E:\poc_cache"


def local_copy_dir(cfg: dict = None, create: bool = True) -> str:
    """报表解析用本地临时副本目录：默认 E:\\poc_cache。
    cfg["local_copy_dir"] 可覆盖；E 盘不可写时退回程序目录 _poc_data/cache。"""
    cfg = cfg or {}
    d = (cfg.get("local_copy_dir") or DEFAULT_LOCAL_COPY_DIR).strip()
    if create:
        try:
            os.makedirs(d, exist_ok=True)
        except Exception:
            d = os.path.join(HERE, "_poc_data", "cache")
            try:
                os.makedirs(d, exist_ok=True)
            except Exception:
                pass
    return d


def _copy_meta_path(cache_dir: str) -> str:
    return os.path.join(cache_dir, "_src_copy_meta.json")


def local_copy_status(cfg: dict = None) -> dict:
    """返回最近一次本地副本信息（源路径/修改时间/大小/副本路径/是否复用）。"""
    cfg = cfg or {}
    try:
        with open(_copy_meta_path(local_copy_dir(cfg, create=False)), "r", encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def source_signature(cfg: dict, fast: bool = False) -> dict:
    """获取当前真实源文件（WPS 云盘/下载目录/云端缓存）的 修改时间+大小 签名。
    fast=True：只扫目录/大小/修改时间/文件头，不用 openpyxl 试开工作簿，
    供自动刷新与切换方向的“后台文件变更检测”使用（不解析 Excel 内容）。"""
    if fast:
        pat = (cfg.get("excel_name_pattern") or "库存报表").strip()
        exts = (".xlsx", ".xlsm")
        main = (cfg.get("excel_path") or "").strip()
        if main and is_part_path(main):
            main = formal_source_path(main)
        cands = []
        if os.path.isfile(main) and os.path.splitext(main)[1].lower() in exts:
            cands.append(main)
        dirs = []
        if os.path.isdir(main):
            dirs.append(main)
        elif os.path.isdir(os.path.dirname(main)):
            dirs.append(os.path.dirname(main))
        dirs.extend(_candidate_dirs(cfg))
        seen_d = set()
        for d in dirs:
            if not d or d in seen_d or not os.path.isdir(d):
                continue
            seen_d.add(d)
            for root, _ds, files in os.walk(d):
                for fn in files:
                    if is_part_path(fn):
                        continue
                    if os.path.splitext(fn)[1].lower() not in exts:
                        continue
                    if pat and pat not in fn:
                        continue
                    cands.append(os.path.join(root, fn))
        best = None
        best_mt = -1.0
        for f in set(cands):
            try:
                if os.path.getsize(f) <= 0 or not _pk_head(f):
                    continue
                mt = os.path.getmtime(f)
            except Exception:
                continue
            if mt > best_mt:
                best, best_mt = f, mt
        if not best:
            raise FileNotFoundError("未找到可读的报表文件（快速签名）")
        src = best
    else:
        src = resolve_source_path(cfg)
    st = os.stat(src)
    return {
        "source_path": os.path.abspath(src),
        "source_mtime": st.st_mtime,
        "source_mtime_ns": st.st_mtime_ns,
        "source_size": st.st_size,
    }


def _pk_head(path: str) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(2) == b"PK"
    except Exception:
        return False


def prepare_local_copy(cfg: dict, status_cb=None) -> str:
    """读取前把真实源文件复制到本地临时目录（默认 E:\\poc_cache），返回本地副本路径。

    云盘/同步目录文件可能被 WPS 或同步进程占用（WinError 5/32），或新版本仍在下载（.part）：
    此时等待 2 秒重试，最多 5 次；期间通过 status_cb（或 cfg["_wait_status_cb"]）提示
    「等待云盘下载完成」；超过次数抛 CloudFileBusyError（由界面转状态栏提示，不弹阻塞框）。

    是否重新复制只看源文件「修改时间 + 大小」（并校验源路径）：
      - 副本存在且签名一致、文件头正常 → 直接复用副本，不重复复制；
      - 签名变化 → 复制到 .part 临时文件 → 校验大小/文件头 → os.replace 原子替换。
    绝不修改源文件；WPS 云盘目录只读不写。"""
    cfg = cfg or {}
    cb = status_cb or cfg.get("_wait_status_cb")
    last_err = None
    for attempt in range(1, CLOUD_RETRY_TIMES + 1):
        try:
            res = _prepare_local_copy_once(cfg)
            if cb is not None:
                try:
                    cb("")
                except Exception:
                    pass
            return res
        except Exception as e:
            if not is_transient_fs_error(e) and not isinstance(e, FileNotFoundError):
                raise
            if isinstance(e, FileNotFoundError) and not _find_part_files(cfg):
                raise               # 目录里根本没有 .part：不是“正在下载”，直接报错不等
            last_err = e
            if attempt >= CLOUD_RETRY_TIMES:
                break
            if cb is not None:
                try:
                    cb(f"等待云盘下载完成…（第 {attempt}/{CLOUD_RETRY_TIMES} 次重试，"
                       f"{int(CLOUD_RETRY_WAIT)} 秒后重试）")
                except Exception:
                    pass
            time.sleep(CLOUD_RETRY_WAIT)
    raise CloudFileBusyError(
        f"等待云盘下载完成超时：云盘文件被占用或仍是 .part 临时文件，"
        f"已按 2 秒间隔重试 {CLOUD_RETRY_TIMES} 次仍失败（{last_err}）")


def _prepare_local_copy_once(cfg: dict) -> str:
    sig = source_signature(cfg)
    src = sig["source_path"]
    if is_part_path(src):
        raise CloudFileBusyError(f"数据源仍是 .part 临时文件（云盘尚未下载完成）：{src}")
    # 同目录存在同名 .part（云端正在下载新版本）→ 视为“尚未下载完成”，等它改名完成再复制
    for pf in (src + ".part", src + ".part.xlsx", formal_source_path(src) + ".part"):
        if os.path.exists(pf):
            raise CloudFileBusyError(f"云端正在下载新版本（存在临时文件 {os.path.basename(pf)}）")
    cache_dir = local_copy_dir(cfg, create=True)
    dst = os.path.join(cache_dir, os.path.basename(src))
    meta = local_copy_status(cfg)
    try:
        same = (
            os.path.exists(dst)
            and os.path.abspath(meta.get("source_path") or "") == src
            and meta.get("source_mtime_ns") == sig["source_mtime_ns"]
            and meta.get("source_size") == sig["source_size"]
            and os.path.getsize(dst) == sig["source_size"]
            and _pk_head(dst)
        )
    except Exception:
        same = False
    if same:
        try:
            meta["reused"] = True
            meta["last_checked_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
            meta["copy_path"] = dst
            with open(_copy_meta_path(cache_dir), "w", encoding="utf-8") as f:
                json.dump(meta, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
        return dst

    # 临时文件不叫 .part.xlsx（避免被任何 *.xlsx 扫描当成候选数据源），就叫 .part
    part = dst + ".part"
    try:
        try:
            shutil.copyfile(src, part)
        except Exception as e:
            if is_transient_fs_error(e):
                raise CloudFileBusyError(f"读取源文件被占用/拒绝访问：{src}（{e}）") from e
            raise
        if os.path.getsize(part) != sig["source_size"] or not _pk_head(part):
            raise CloudFileBusyError(f"本地副本校验失败（源文件可能仍在写入/大小变化）: {src}")
        try:
            os.replace(part, dst)
        except Exception as e:
            if not is_transient_fs_error(e):
                raise
            # 目标副本被占用（例如上一次读取的句柄未释放）：换一个唯一副本名，不阻塞读取
            alt = os.path.join(cache_dir, f"{os.path.splitext(os.path.basename(src))[0]}"
                                           f"_{os.getpid()}_{int(time.time())}.xlsx")
            try:
                os.replace(part, alt)
                dst = alt
            except Exception:
                raise CloudFileBusyError(f"本地副本替换被占用：{dst}（{e}）") from e
    finally:
        try:
            if os.path.exists(part):
                os.remove(part)
        except Exception:
            pass
    meta_out = {
        "source_path": src,
        "source_mtime": sig["source_mtime"],
        "source_mtime_ns": sig["source_mtime_ns"],
        "source_size": sig["source_size"],
        "copy_path": dst,
        "copied_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "last_checked_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "reused": False,
    }
    try:
        tmp_meta = _copy_meta_path(cache_dir) + ".tmp"
        with open(tmp_meta, "w", encoding="utf-8") as f:
            json.dump(meta_out, f, ensure_ascii=False, indent=2)
        os.replace(tmp_meta, _copy_meta_path(cache_dir))
    except Exception:
        pass
    return dst


def is_cloud_cache_path(path: str) -> bool:
    """判断路径是不是助手自己下载的云端最新缓存副本。"""
    try:
        base = os.path.abspath(cloud_cache_dir(create=False))
        return os.path.abspath(path or "").startswith(base + os.sep)
    except Exception:
        return False


def cloud_cache_meta() -> dict:
    """读取最近一次云端副本下载记录（fver/fsize/fname/path/saved_at）。"""
    try:
        p = os.path.join(cloud_cache_dir(create=False), "_meta.json")
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def cloud_cache_is_current(cv: dict) -> bool:
    """缓存副本是否已对应云端当前 fver/fsize 且文件可读。"""
    if not cv or not cv.get("fsize"):
        return False
    meta = cloud_cache_meta()
    p = meta.get("path") or ""
    if not p or not os.path.exists(p):
        return False
    try:
        if int(meta.get("fsize") or 0) != int(cv.get("fsize") or 0):
            return False
        if cv.get("fver") is not None and meta.get("fver") != cv.get("fver"):
            return False
    except Exception:
        return False
    return bool(_probe_sheets(p))


def cloud_download(cfg: dict, fname: str = "", fver=None, expected_size=None,
                   timeout: int = 30) -> str:
    """从金山文档分享链接下载最新表格到 data/cloud_cache/（原子替换）。

    匿名下载流程：先取 /api/office/file/<sid>/download 返回的临时 download_url，
    再下载实体文件；下载后校验 ZIP 文件头与可选字节数，写临时文件成功再替换，
    绝不修改/覆盖用户 WPS 同步目录里的原文件。失败抛异常由调用方决定是否回退本地。
    """
    import urllib.request
    sid = _cloud_sid(cfg)
    if not sid:
        raise ValueError("配置里没有有效的云端分享链接 cloud_url")
    pat = (cfg.get("excel_name_pattern") or "库存报表").strip()
    if not fname:
        cv = cloud_version(cfg, timeout=min(timeout, 8)) or {}
        fname = cv.get("fname") or ""
        if expected_size is None:
            expected_size = cv.get("fsize")
        if fver is None:
            fver = cv.get("fver")
    fname = os.path.basename(fname or "").strip() or (pat + ".xlsx")
    if pat and pat not in fname:
        fname = f"{pat}_{fname}"
    cache_dir = cloud_cache_dir(create=True)
    dest = os.path.join(cache_dir, fname)

    # 已下载并校验过同一版本就直接复用，避免自动轮询重复下载 3.8MB
    meta = cloud_cache_meta()
    if (os.path.exists(dest) and fver is not None and meta.get("fver") == fver
            and (expected_size is None or int(meta.get("fsize") or 0) == int(expected_size))
            and _probe_sheets(dest)):
        return dest

    headers = {"User-Agent": "Mozilla/5.0",
               "Referer": f"https://www.kdocs.cn/view/l/{sid}"}
    api = f"https://www.kdocs.cn/api/office/file/{sid}/download"
    req = urllib.request.Request(api, headers=headers)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        j = json.loads(resp.read().decode("utf-8"))
    dl = (j.get("download_url") or "").strip()
    if not dl:
        raise RuntimeError("云端未返回下载直链（分享链接可能失效或已关闭下载）")

    # 先下载为 .part 临时文件（绝不以 .xlsx 结尾，避免被任何候选扫描当成正式数据源），
    # 下载完成、句柄释放并校验可读后，再 os.replace 原子改名为正式 xlsx；助手只读改名完成的正式文件。
    tmp = dest + ".part"
    try:
        req2 = urllib.request.Request(dl, headers={"User-Agent": "Mozilla/5.0",
                                                   "Referer": f"https://www.kdocs.cn/l/{sid}"})
        total = 0
        with urllib.request.urlopen(req2, timeout=timeout) as resp, open(tmp, "wb") as f:
            while True:
                chunk = resp.read(1024 * 256)
                if not chunk:
                    break
                f.write(chunk)
                total += len(chunk)
        if total < 1024:
            raise RuntimeError(f"下载文件异常（仅 {total} 字节）")
        with open(tmp, "rb") as f:
            if f.read(2) != b"PK":
                raise RuntimeError("下载文件不是有效的 xlsx（缺少 ZIP 文件头）")
        if expected_size and int(expected_size) != total:
            # 云端版本在下载期间又变了：先判断 xlsx 是否完整可读，可读则保留并在下轮再拉
            if not _probe_sheets(tmp, allow_part=True):
                raise RuntimeError(f"下载大小 {total} 与云端 {expected_size} 不一致且文件不可读")
        if not _probe_sheets(tmp, allow_part=True):
            raise RuntimeError("下载的表格无法被 openpyxl 打开")
        time.sleep(0.05)        # 给杀毒/同步进程一点时间释放对新文件的扫描句柄
        _replace_with_retry(tmp, dest)
    finally:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except Exception:
            pass

    meta = {"fver": fver, "fsize": total, "fname": fname, "path": dest,
            "saved_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    mp = os.path.join(cache_dir, "_meta.json")
    mtmp = mp + ".part"
    try:
        with open(mtmp, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)
        os.replace(mtmp, mp)
    except Exception:
        pass
    return dest


def _resolve_sheet_names(path: str) -> list:
    """读取本地副本页签列表；不可读返回空列表。"""
    return _probe_sheets(path) or []


def _match_sheet(names: list, want: str, hidden_names=None):
    """在页签列表里匹配目标页签；返回 (实际页签名, 是否命中显式目标)。

    重点：优先只在**可见页签**里匹配。工作簿常同时残留隐藏的旧日期模板页签
    （例如隐藏的『1月2日』与可见的『1月2日 』同名只差尾空格），若按精确名先匹配
    会优先读到隐藏旧表导致数量严重偏少；因此先可见页签全等→可见页签去首尾空格→
    才允许回退隐藏页签。want 为空时取第一个可见页签（首个即最新日期）。"""
    if not names:
        return "", False
    hidden = set(hidden_names or [])
    visible = [s for s in names if s not in hidden]
    pool = visible or list(names)
    if not want or not want.strip():
        return pool[0], True
    w = want.strip()
    for s in pool:
        if s == w:
            return s, True
    for s in pool:
        if s.strip() == w:
            return s, True
    # 可见页签都匹配不到时，才回退到隐藏页签（如整张表只有隐藏的旧页签）
    if visible and len(visible) != len(names):
        for s in names:
            if s in hidden and (s == w or s.strip() == w):
                return s, True
    return pool[0], False


def list_sheets(xlsx_path: str):
    """列出可见页签；隐藏的旧日期模板页签不暴露给界面下拉。"""
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    try:
        names = list(wb.sheetnames)
        vis = []
        for s in names:
            try:
                if str(getattr(wb[s], "sheet_state", "visible")).lower() == "visible":
                    vis.append(s)
            except Exception:
                pass
        return vis or names
    finally:
        wb.close()


def list_sheets_for(cfg: dict):
    """页签枚举：先用 E 盘本地副本解析；副本准备/解析失败才回退 COM 或已打开的簿。"""
    try:
        return list_sheets(prepare_local_copy(cfg))
    except Exception:
        com = _com_match_workbook(cfg)
        if com is not None:
            _app, wb = com
            return [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)]
        raise


def _match_map(brand: str, mp: dict):
    """品牌包含关键词 → 映射值；命中最长关键词。"""
    hit, hit_len = None, -1
    for kw, val in mp.items():
        if kw and kw in brand and len(kw) > hit_len:
            hit, hit_len = val, len(kw)
    return hit


def supplier_for(cfg: dict, brand: str):
    """采购入库：红字组优先并入恒逸稳，再走供应商映射（仅精确键 + 用户维护别名，禁止模糊改写）。
    返回(档案名, 待核实标记)。"""
    brand_s = str(brand or "").strip()
    cfg = cfg or {}
    red = cfg.get("red_group", {})
    bkey = norm_brand_key(brand_s)
    if bkey and any(norm_brand_key(k) in bkey for k in (red.get("keywords") or []) if str(k or "").strip()):
        return red.get("supplier", "恒逸  稳"), False
    mp = cfg.get("supplier_map", {}) or {}
    exact = {norm_brand_key(k): v for k, v in mp.items() if norm_brand_key(k) and v}
    if bkey in exact:
        return exact[bkey], False
    # 别名表由用户维护（如 恒邦(桐昆) → 恒邦）
    for k, v in (cfg.get("brand_alias") or {}).items():
        if norm_brand_key(k) == bkey:
            vk = norm_brand_key(v)
            if vk in exact:
                return exact[vk], False
    return None, True  # 未命中，需人工在参照里核实


def transfer_wh_for(cfg: dict, remark: str):
    """调拨转入：来源仓库按备注关键词映射。返回(仓库名, 待核实标记)。"""
    mp = cfg.get("transfer_warehouse", {})
    for kw, wh in mp.items():
        if kw in ("note",):
            continue
        if kw in remark:
            return wh, False
    return None, True


def transfer_pieces_from_remark(remark: str, total_pieces):
    """从备注解析实际调拨转入件数。
    例：备注「T400—新厂转26件（转入）」且当日入库 68 件 → 调拨 26 件、其余 42 件为采购入库。
    没有写明件数（仅「转入」）时返回 (None, False)，沿用整行都算调拨的旧逻辑。
    返回 (transfer_pieces, split_explicit)。
    """
    text = str(remark or "")
    if "转入" not in text and "调入" not in text:
        return None, False
    m = re.search(r"(?:转入|调入|调拨|(?<!转)转)\s*(\d+(?:\.\d+)?)\s*件", text)
    if not m:
        m = re.search(r"(\d+(?:\.\d+)?)\s*件\s*(?:转入|调入)", text)
    if not m:
        return None, False
    try:
        n = float(m.group(1))
    except Exception:
        return None, False
    try:
        total = float(total_pieces)
    except Exception:
        total = 0.0
    if n <= 0:
        return None, False
    if total > 0 and n > total:
        n = total
    return n, True


def _pick_ws(wb, name: str):
    if not name:
        return wb.active
    if name in wb.sheetnames:
        return wb[name]
    for s in wb.sheetnames:  # 容错首尾空格
        if s.strip() == name.strip():
            return wb[s]
    raise KeyError(f"Worksheet {name!r} does not exist. 可用页签: {wb.sheetnames}")


# ---------- COM 直读 WPS 客户端已打开的工作簿（无需另存本地） ----------

# 表格组件可能注册的 ProgID：KET 为新版 WPS 表格，Excel 为兼容层回退。
_COM_PROGIDS = ("KET.Application", "Ket.Application", "Excel.Application")


def _com_app_sig(app) -> tuple:
    """实例去重签名：该实例下全部工作簿完整路径（去重键，避免同一实例被重复加入）。"""
    names = []
    try:
        cnt = app.Workbooks.Count
    except Exception:
        return ()
    for i in range(1, cnt + 1):
        try:
            names.append(app.Workbooks(i).FullName)
        except Exception:
            continue
    return tuple(sorted(names))


def _com_active_apps():
    """收集本机所有正在运行的表格 COM 实例（按工作簿路径签名去重）。

    现代 WPS 可能把不同文档拆在多个宿主实例里，而 ROT 往往只注册部分实例的
    全局对象；除 GetActiveObject 外，调用方还会按配置路径做文件型绑定反推
    Application，从而覆盖未注册 ROT 全局对象的宿主实例。
    """
    apps = []
    seen = set()

    def _add(app):
        sig = _com_app_sig(app)
        if sig in seen:
            return
        seen.add(sig)
        apps.append(app)

    try:
        import win32com.client as win32
    except Exception:
        return apps
    for prog in _COM_PROGIDS:
        try:
            _add(win32.GetActiveObject(prog))
        except Exception:
            continue
    return apps


def _com_workbook_match(wb, cfg: dict) -> bool:
    """按配置路径（优先，规范化后全等）或文件名关键词子串匹配已打开工作簿。"""
    pat = (cfg.get("excel_name_pattern") or "库存报表").strip()
    want_path = os.path.normpath((cfg.get("excel_path") or "").strip())
    try:
        name = wb.Name or ""
        full = os.path.normpath(wb.FullName or "")
    except Exception:
        name, full = "", ""
    if want_path and full == want_path:
        return True
    return bool(pat and pat in name)


def _com_match_workbook(cfg: dict):
    """连本机正在运行的表格组件，按文件名关键词（或完整路径）匹配已打开工作簿。

    返回 (app, wb)；连不上或没匹配到返回 None（调用方回退本地文件）。
    """
    try:
        import win32com.client as win32
    except Exception:
        return None

    apps = _com_active_apps()

    # 1) ROT 注册的各实例：枚举其工作簿，按路径/关键词匹配。
    for app in apps:
        try:
            cnt = app.Workbooks.Count
        except Exception:
            continue
        for i in range(1, cnt + 1):
            try:
                wb = app.Workbooks(i)
            except Exception:
                continue
            if _com_workbook_match(wb, cfg):
                return app, wb

    # 2) 文件型绑定反推：未注册 ROT 全局对象的宿主实例，按配置路径直接定位
    #    已在客户端打开的簿（文件须已存在；客户端未打开时绑定失败则回退本地文件）。
    want_path = os.path.normpath((cfg.get("excel_path") or "").strip())
    if want_path and os.path.exists(want_path):
        try:
            wb = win32.GetObject(want_path)
            if _com_workbook_match(wb, cfg):
                return wb.Application, wb
        except Exception:
            pass
    return None


def _com_to_grid(v) -> list:
    """把 COM UsedRange.Value 归一化成二维 list（0-based）。"""
    if v is None:
        return []
    if isinstance(v, tuple) and v and isinstance(v[0], tuple):
        return [list(row) for row in v]
    if isinstance(v, tuple):
        return [list(v)]
    return [[v]]


def _com_sheet_grid(wb, sheet_name: str) -> list:
    target = None
    sn = (sheet_name or "").strip()
    for i in range(1, wb.Sheets.Count + 1):
        sh = wb.Sheets(i)
        if sh.Name.strip() == sn:
            target = sh
            break
    if target is None:
        target = wb.Sheets(1)
    return _com_to_grid(target.UsedRange.Value)


class _GridSheet:
    """把二维数组包装成 openpyxl 工作表同款接口（max_row / cell().value）。"""

    def __init__(self, grid: list):
        self._g = grid
        self.max_row = len(grid)
        self.max_column = max((len(r) for r in grid), default=0)

    def cell(self, row: int, column: int):
        class _C:
            def __init__(self, v):
                self.value = v
        v = None
        if 1 <= row <= len(self._g):
            rowcells = self._g[row - 1]
            if 1 <= column <= len(rowcells):
                v = rowcells[column - 1]
        return _C(v)


def _load_ws(cfg: dict, sheet_name: str = None):
    """加载指定页签为只读工作表。

    默认本地副本优先（prefer_local=True）：在线宿主 COM 常未注册 ROT，文件型绑定
    还可能把并未真正打开的旧副本拉起直读，导致读到空表；本地最新副本可读时以本地为准。
    本地不可读时才回退 COM 直读客户端已打开簿。

    返回 (ws, wb)：wb 非 None 表示 openpyxl 簿，用完需 close；COM 视图 wb=None。
    ws 上挂 _resolved_sheet（实际读到的页签名）与 _sheet_hit（是否命中显式指定页签）。
    """
    want = sheet_name or cfg.get("sheet_name", "")
    local_path = None
    prep_err = None
    try:
        # E 盘本地副本优先：WPS 云盘/云端缓存先按 mtime+size 决定是否复制，再只解析本地副本
        local_path = prepare_local_copy(cfg)
    except CloudFileBusyError:
        # 云盘仍在下/被占用：已经把「等待云盘下载完成」提示抛给上层，不再回退 COM 读半成品
        raise
    except Exception as e:
        local_path = None
        prep_err = e

    # 严格本地副本解析；只有本地副本无法准备时才回退 COM 直读客户端已打开簿
    # 自动刷新（_no_com=True）禁止走 COM，避免与 POC 自动化/界面消息泵共用任何 COM 资源
    use_com = (local_path is None) and (not bool(cfg.get("_no_com")))
    com = _com_match_workbook(cfg) if use_com else None
    if com is not None:
        _app, wb = com
        names = [wb.Sheets(j).Name for j in range(1, wb.Sheets.Count + 1)]
        hidden = []
        for j in range(1, wb.Sheets.Count + 1):
            try:
                if int(wb.Sheets(j).Visible or 0) == 0:
                    hidden.append(wb.Sheets(j).Name)
            except Exception:
                pass
        actual, hit = _match_sheet(names, want, hidden)
        ws = _GridSheet(_com_sheet_grid(wb, actual))
        ws._resolved_sheet = actual
        ws._sheet_hit = hit
        return ws, None

    if local_path is None:
        raise FileNotFoundError(f"本地副本不可读，且 COM 未匹配到客户端已打开的工作簿（{prep_err}）")
    wb = None
    for _try in range(CLOUD_RETRY_TIMES):
        try:
            # 云盘文件被 WPS / 同步进程占用时：读的是 E 盘本地副本，复制失败同样重试
            wb = openpyxl.load_workbook(local_path, data_only=True)
            break
        except Exception as _e:
            if not is_transient_fs_error(_e) or _try >= CLOUD_RETRY_TIMES - 1:
                if is_transient_fs_error(_e):
                    raise CloudFileBusyError(
                        f"读取本地副本被占用/拒绝访问（已重试 {CLOUD_RETRY_TIMES} 次）：{local_path}（{_e}）") from _e
                raise
            cb = cfg.get("_wait_status_cb")
            if cb is not None:
                try:
                    cb(f"等待云盘下载完成…（第 {_try + 1}/{CLOUD_RETRY_TIMES} 次重试，"
                       f"{int(CLOUD_RETRY_WAIT)} 秒后重试）")
                except Exception:
                    pass
            time.sleep(CLOUD_RETRY_WAIT)
    hidden = []
    for s in wb.sheetnames:
        try:
            if str(getattr(wb[s], "sheet_state", "visible")).lower() != "visible":
                hidden.append(s)
        except Exception:
            pass
    actual, hit = _match_sheet(wb.sheetnames, want, hidden)
    ws = _pick_ws(wb, actual)
    ws._resolved_sheet = actual
    ws._sheet_hit = hit
    return ws, wb


def read_rows(cfg: dict, direction: str):
    ws, wb = _load_ws(cfg)
    cfg["_resolved_sheet"] = getattr(ws, "_resolved_sheet", "")
    cfg["_sheet_hit"] = getattr(ws, "_sheet_hit", True)
    rows = _parse_list_rows(ws, cfg, direction)
    if wb is not None:
        wb.close()
    return rows


def read_all_rows(cfg: dict):
    """一次读出全部出入库行（领用/转出/采购/转入），混排返回，每行带 kind。"""
    ws, wb = _load_ws(cfg)
    cfg["_resolved_sheet"] = getattr(ws, "_resolved_sheet", "")
    cfg["_sheet_hit"] = getattr(ws, "_sheet_hit", True)
    rows = _parse_list_rows(ws, cfg, "all")
    if wb is not None:
        wb.close()
    return rows


def _parse_list_rows(ws, cfg: dict, direction: str):
    cm = cfg["column_map"]
    col = {k: col_letter_to_index(v) for k, v in cm.items()}
    dec = cfg.get("weight_decimals", 2)

    rows = []
    last_brand = ""
    last_brand_unknown = False
    last_brand_row = None
    wl = brand_whitelist(cfg)
    remark_kws = brand_remark_keywords(cfg)
    stop_kws = brand_stop_keywords(cfg)
    for r in range(cfg["data_start_row"], ws.max_row + 1):
        # 品牌列只从 xlsx 单元格直读原文，禁止 OCR / 字形改写
        raw_v = ws.cell(row=r, column=col.get("brand", 1)).value
        raw = str(raw_v).strip() if raw_v is not None else ""
        oral = ""
        brand_unknown = False
        brand_stop = False
        brand_change_reason = ""
        brand_source = ""
        brand_carried_from = None
        if raw:
            if is_oral_brand(raw, cfg):
                oral = raw  # 口语备忘，不是厂家，沿用上一有效厂家
                brand_unknown = last_brand_unknown
                brand_source = "空单元格沿用" if last_brand else ""
                brand_change_reason = "口语备忘剥离，沿用上一行品牌" if last_brand else ""
                brand_carried_from = last_brand_row
            elif any(k and k in raw for k in remark_kws):
                oral = raw  # 备注词（不送了/停送/取消等）：剥离到备注，品牌待确认（不沿用上一品牌）
                brand_unknown = True
                brand_stop = any(k and k in raw for k in stop_kws)
                brand_source = "备注词剥离"
                brand_change_reason = "备注词剥离（停供/取消）" if brand_stop else "备注词剥离"
            else:
                # 仅全字符串精确匹配白名单 / 用户维护别名；未命中保留原文待人工确认，绝不静默替换
                _exact, _kind = resolve_brand_exact(raw, cfg, extra_whitelist=wl)
                if _exact:
                    last_brand = _exact
                    last_brand_unknown = False
                    last_brand_row = r
                    if _kind == "whitelist":
                        brand_source = "白名单"
                        brand_change_reason = "白名单精确匹配"
                    elif _kind == "alias":
                        brand_source = "白名单"
                        brand_change_reason = "白名单别名映射"
                    elif str(_kind).startswith("red_group"):
                        brand_source = "红字组"
                        brand_change_reason = "红字组配置（用户维护关键词，统一入恒逸稳）"
                    else:
                        brand_source = "白名单"
                        brand_change_reason = "白名单精确匹配"
                else:
                    # 白名单未命中：按原文直接采用，绝不自动归并/改写成候选品牌；
                    # 仅记录候选备查，不弹窗阻断，供应商未配映射时由 POC 参照按品牌名试搜。
                    last_brand = raw
                    last_brand_unknown = False
                    last_brand_row = r
                    brand_source = "原文直用"
                    brand_change_reason = "白名单未命中，按原文直接采用（不自动归并）"
        else:
            brand_source = "空单元格沿用" if last_brand else ""
            brand_change_reason = "空单元格沿用上一行品牌" if last_brand else ""
            brand_carried_from = last_brand_row
            brand_unknown = last_brand_unknown
        brand = last_brand
        if brand in SKIP_BRANDS:
            continue
        bmeta = {
            "brand_raw": raw, "brand_unknown": brand_unknown, "brand_stop": brand_stop,
            "brand_source": brand_source, "brand_change_reason": brand_change_reason,
            "brand_carried_from": brand_carried_from,
        }

        spec = ws.cell(row=r, column=col.get("spec", 2)).value
        grade = ws.cell(row=r, column=col.get("grade", 3)).value
        batch = ws.cell(row=r, column=col["batch_no"]).value
        batch = str(batch).strip() if batch is not None else ""
        remark_v = ws.cell(row=r, column=col.get("remark", 13)).value
        remark = _join_remark(oral, str(remark_v).strip() if remark_v is not None else "")

        out_dir = direction in ("outbound", "all")
        in_dir = direction in ("inbound_purchase", "inbound_transfer", "inbound_mixed", "all")

        # 出库段（领用 / 转出）
        if out_dir:
            pieces = to_number(ws.cell(row=r, column=col["out_qty_pieces"]).value)
            weight = to_number(ws.cell(row=r, column=col["out_weight"]).value)
            if pieces is not None and pieces > 0 and batch:
                is_transfer_out = "转出" in remark
                fixed = cfg.get("fixed_outbound", {})
                rows.append({
                    "row": r, "brand": brand,
                    "spec": str(spec).strip() if spec is not None else "",
                    "grade": str(grade).strip() if grade is not None else "",
                    "batch_no": batch, "pieces": pieces, "weight": round(weight, dec) if weight is not None else None,
                    "remark": remark, "kind": "转出" if is_transfer_out else "领用",
                    "dept": fixed.get("dept", ""), "operator": fixed.get("operator", ""),
                    "receiver": fixed.get("receiver", ""),
                    **bmeta,
                })

        # 入库段（采购 / 调拨转入）；备注含“转入”且写了转入件数时按件数拆分：
        # 例如当日入库 68 件、备注「转26件（转入）」→ 调拨入库 26 件 + 采购入库 42 件。
        if in_dir:
            pieces = to_number(ws.cell(row=r, column=col["in_qty_pieces"]).value)
            weight = to_number(ws.cell(row=r, column=col["in_weight"]).value)
            if pieces is not None and pieces > 0 and batch:
                is_transfer = "转入" in remark
                transfer_pcs, transfer_split = (transfer_pieces_from_remark(remark, pieces)
                                                if is_transfer else (None, False))
                if transfer_split and transfer_pcs is not None and 0 < transfer_pcs < pieces:
                    rest_pcs = round(float(pieces) - float(transfer_pcs), 4)
                    if rest_pcs <= 0:
                        rest_pcs = 0.0
                    if weight is not None:
                        transfer_wt = round(float(weight) * float(transfer_pcs) / float(pieces), dec)
                        rest_wt = round(float(weight) - transfer_wt, dec)
                    else:
                        transfer_wt = rest_wt = None
                    wh, wh_pending = transfer_wh_for(cfg, remark)
                    sup, pending = supplier_for(cfg, brand)
                    common = {
                        "row": r, "brand": brand,
                        "spec": str(spec).strip() if spec is not None else "",
                        "grade": str(grade).strip() if grade is not None else "",
                        "batch_no": batch, "remark": remark,
                        "split_from_row": True, "split_total_pieces": pieces,
                        "split_total_weight": round(weight, dec) if weight is not None else None,
                        **bmeta,
                    }
                    if direction in ("inbound_purchase", "inbound_mixed", "all") and rest_pcs > 0:
                        rows.append(dict(common, pieces=rest_pcs, weight=rest_wt, kind="purchase",
                                         supplier=sup, supplier_pending=pending))
                    if direction in ("inbound_transfer", "inbound_mixed", "all"):
                        rows.append(dict(common, pieces=transfer_pcs, weight=transfer_wt, kind="transfer",
                                         warehouse=wh, warehouse_pending=wh_pending))
                elif direction == "inbound_purchase" and is_transfer:
                    pass  # 采购入库视图排除整行转入
                elif direction == "inbound_transfer" and not is_transfer:
                    pass  # 调拨视图只留转入行
                elif is_transfer:
                    wh, wh_pending = transfer_wh_for(cfg, remark)
                    rows.append({
                        "row": r, "brand": brand,
                        "spec": str(spec).strip() if spec is not None else "",
                        "grade": str(grade).strip() if grade is not None else "",
                        "batch_no": batch, "pieces": pieces, "weight": round(weight, dec) if weight is not None else None,
                        "remark": remark, "kind": "transfer",
                        "warehouse": wh, "warehouse_pending": wh_pending,
                        **bmeta,
                    })
                else:
                    sup, pending = supplier_for(cfg, brand)
                    rows.append({
                        "row": r, "brand": brand,
                        "spec": str(spec).strip() if spec is not None else "",
                        "grade": str(grade).strip() if grade is not None else "",
                        "batch_no": batch, "pieces": pieces, "weight": round(weight, dec) if weight is not None else None,
                        "remark": remark, "kind": "purchase",
                        "supplier": sup, "supplier_pending": pending,
                        **bmeta,
                    })
    return rows


def summarize(rows):
    pcs = sum(x["pieces"] or 0 for x in rows)
    wt = round(sum(x["weight"] or 0 for x in rows), 2)
    return len(rows), pcs, wt


def read_balance(cfg: dict, sheet_name: str = None):
    """读取表格结存（K 结存件数 / L 结存重量），按批号汇总。

    sheet_name 可覆盖配置里的页签（用于独立校验页选最新日期）。
    返回 list[dict]：批号/品牌/规格/等级/结存件数/结存重量/备注。
    """
    cm = cfg["column_map"]
    col = {k: col_letter_to_index(v) for k, v in cm.items()}
    dec = cfg.get("weight_decimals", 2)

    ws, wb = _load_ws(cfg, sheet_name)
    cfg["_resolved_sheet"] = getattr(ws, "_resolved_sheet", "")
    cfg["_sheet_hit"] = getattr(ws, "_sheet_hit", True)

    merged = {}
    order = []
    last_brand = ""
    for r in range(cfg["data_start_row"], ws.max_row + 1):
        raw = ws.cell(row=r, column=col.get("brand", 1)).value
        raw = str(raw).strip() if raw is not None else ""
        oral = ""
        if raw:
            if is_oral_brand(raw, cfg):
                oral = raw
            else:
                last_brand = raw
        brand = last_brand
        if brand in SKIP_BRANDS:
            continue
        batch = ws.cell(row=r, column=col["batch_no"]).value
        batch = str(batch).strip().upper() if batch is not None else ""
        if not batch:
            continue
        spec = ws.cell(row=r, column=col.get("spec", 2)).value
        grade = ws.cell(row=r, column=col.get("grade", 3)).value
        g = str(grade).strip() if grade is not None else ""
        remark_v = ws.cell(row=r, column=col.get("remark", 13)).value
        remark = _join_remark(oral, str(remark_v).strip() if remark_v is not None else "")
        pieces = to_number(ws.cell(row=r, column=col.get("balance_pieces", 11)).value)
        weight = to_number(ws.cell(row=r, column=col.get("balance_weight", 12)).value)
        pack_raw = ws.cell(row=r, column=col.get("pack_weight", 19)).value
        pack_raw = str(pack_raw).strip() if pack_raw is not None else ""
        pack_num = to_number(pack_raw)

        # 分组键用 批号+等级：同批号下 AA 定重档与 A/B 散重档分开汇总，
        # 避免把 A 级散件的件数/重量并进 AA 定重行。
        key = (batch, g)
        if key not in merged:
            merged[key] = {
                "batch_no": batch, "brand": brand,
                "spec": str(spec).strip() if spec is not None else "",
                "grade": g,
                "pieces": 0.0, "weight": 0.0, "remark": remark,
                "pack_weight": None, "pack_raw": "",
            }
            order.append(key)
        if pieces is not None:
            merged[key]["pieces"] += pieces
        if weight is not None:
            merged[key]["weight"] += weight
        # 单包重量：多行优先保留有效数值；有有效数值时清掉 #DIV/0! 等错误文本，
        # 仅在整批号都没有有效数值时，才把错误/文本留作提示。
        if pack_num is not None:
            if merged[key]["pack_weight"] is None:
                merged[key]["pack_weight"] = round(pack_num, 2)
            merged[key]["pack_raw"] = ""
        elif not merged[key]["pack_weight"] and pack_raw:
            merged[key]["pack_raw"] = pack_raw
    if wb is not None:
        wb.close()

    rows = []
    for b in order:
        x = merged[b]
        x["pieces"] = round(x["pieces"], dec)
        x["weight"] = round(x["weight"], dec)
        if abs(x["pieces"]) <= 1e-9 and abs(x["weight"]) <= 1e-9:
            continue  # 结存为 0 的批号不参与对比
        rows.append(x)
    return rows


def _rows_by_header(data):
    """按表头名解析 POC 库存行，返回 [{batch, pieces, weight, unit, brand, spec, grade, warehouse, name}, ...]。"""
    rows = list(data)
    if not rows:
        return []
    hdr = [str(x).strip() if x is not None else "" for x in rows[0]]

    def col(name):
        for i, h in enumerate(hdr):
            if h == name:
                return i
        return None

    cols = {k: col(k) for k in ("批号", "件数", "重量", "单件重", "品牌",
                                "规格", "等级", "仓库", "存货名称")}

    def get(r, name):
        i = cols.get(name)
        if i is None or i >= len(r) or r[i] is None:
            return ""
        return str(r[i]).strip()

    bi = cols.get("批号")
    out = []
    for r in rows[1:]:
        if bi is None or bi >= len(r):
            continue
        batch = r[bi]
        out.append({
            "batch": batch,
            "pieces": to_number(r[cols["件数"]]) if cols.get("件数") is not None and cols["件数"] < len(r) else None,
            "weight": to_number(r[cols["重量"]]) if cols.get("重量") is not None and cols["重量"] < len(r) else None,
            "unit": to_number(r[cols["单件重"]]) if cols.get("单件重") is not None and cols["单件重"] < len(r) else None,
            "brand": get(r, "品牌"), "spec": get(r, "规格"), "grade": get(r, "等级"),
            "warehouse": get(r, "仓库"), "name": get(r, "存货名称"),
        })
    return out


def read_poc_export(path: str) -> dict:
    """解析 POC 库存查询导出的 Excel/CSV，按批号聚合件数/重量，并保留逐行档案字段。

    支持 .xls（xlrd）/ .xlsx（openpyxl）/ .csv。
    返回 {批号(upper): {"pieces", "weight", "unit_weight", "brand", "spec", "grade",
    "warehouse", "name", "rows": [逐行 {batch, pieces, weight, unit_weight, brand, spec, grade, warehouse, name}]}}，
    结构与实时读取（PocClient.read_stock）一致；brand/spec/grade/warehouse 用于
    『表格无此批号』账外批次开单时自动补全单据字段。
    """
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            data = [{k.strip(): v for k, v in row.items()} for row in reader]
        rows = []
        for d in data:
            rows.append({
                "batch": d.get("批号"), "pieces": to_number(d.get("件数")),
                "weight": to_number(d.get("重量")), "unit": to_number(d.get("单件重")),
                "brand": str(d.get("品牌") or "").strip(), "spec": str(d.get("规格") or "").strip(),
                "grade": str(d.get("等级") or "").strip(),
                "warehouse": str(d.get("仓库") or "").strip(),
                "name": str(d.get("存货名称") or "").strip(),
            })
    elif ext == ".xlsx":
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        rows = _rows_by_header(ws.iter_rows(values_only=True))
        wb.close()
    else:  # .xls（老 BIFF 格式，需 xlrd）
        import xlrd
        book = xlrd.open_workbook(path)
        sh = book.sheet_by_index(0)
        data = [sh.row_values(r) for r in range(sh.nrows)]
        rows = _rows_by_header(data)

    stock = {}
    for r in rows:
        batch = r.get("batch")
        if batch is None:
            continue
        b = str(batch).strip().upper()
        if not b:
            continue
        if b not in stock:
            stock[b] = {"pieces": 0.0, "weight": 0.0, "unit_weight": None, "brand": "",
                        "spec": "", "grade": "", "warehouse": "", "name": "", "rows": []}
        e = stock[b]
        pieces = r.get("pieces") or 0.0
        weight = r.get("weight") or 0.0
        unit = r.get("unit")
        e["pieces"] += pieces
        e["weight"] += weight
        if unit is not None and unit > 0 and e["unit_weight"] is None:
            e["unit_weight"] = round(unit, 2)
        for key in ("brand", "spec", "grade", "warehouse", "name"):
            val = str(r.get(key) or "").strip()
            if val and not e[key]:
                e[key] = val
        e["rows"].append({
            "batch": b, "pieces": round(pieces, 2), "weight": round(weight, 2),
            "unit_weight": round(unit, 2) if unit is not None and unit > 0 else None,
            "brand": str(r.get("brand") or "").strip(),
            "spec": str(r.get("spec") or "").strip(),
            "grade": str(r.get("grade") or "").strip(),
            "warehouse": str(r.get("warehouse") or "").strip(),
            "name": str(r.get("name") or "").strip(),
        })
    for e in stock.values():
        e["pieces"] = round(e["pieces"], 2)
        e["weight"] = round(e["weight"], 2)
        # 同批号多等级：展示用等级合并显示；开单时按 rows 逐行处理
        grades = []
        for rr in e["rows"]:
            g = rr.get("grade", "")
            if g and g not in grades:
                grades.append(g)
        if len(grades) > 1:
            e["grade"] = "/".join(grades)
    return stock


def lookup_poc_brand(poc_stock: dict, batch: str):
    """按完整批号在 POC 库存里精确反查厂家（品牌）。
    严禁去后缀 / 前缀 / 包含匹配：NT-134267048S 与 E-315267048S 是两个不同批号。"""
    if not poc_stock or batch is None:
        return None
    key = norm_brand_key(batch)
    if not key:
        return None
    for pb, v in poc_stock.items():
        if norm_brand_key(pb) != key:
            continue
        br = str((v or {}).get("brand") or "").strip()
        if br:
            return br
    return None


def _norm_s(s):
    return re.sub(r"\s+", "", str(s or "")).lower()


def _optical_feature_match(remark, spec, name):
    """报表行的光学特征（备注/规格）与 POC 存货名称是否同属一个特征。
    例：备注「大有光阳离子」能命中存货名称「大有光阳离子」。"""
    for seg in (remark, spec):
        ns = _norm_s(seg)
        if not ns:
            continue
        nn = _norm_s(name)
        if ns and nn and (ns in nn or nn in ns):
            return True
    return False


def _spec_dan(spec):
    """解析规格的旦数（dt 前数字），用于同特征多品牌时按旦数接近度选。"""
    m = re.search(r"(\d+(?:\.\d+)?)\s*dt", str(spec or "").lower())
    return float(m.group(1)) if m else None


def infer_brand_from_history(poc_stock: dict, batch: str, spec: str = "", remark: str = ""):
    """品牌历史推断只产候选、绝不自动写入：
    ① 只按完整批号精确命中（禁止尾部/包含匹配，禁止借用其它批号）；
    ② 不做光学特征/旦数/字形推断（恒通 绝不会被推成 恒腾）；
    ③ 无论候选是否唯一，最终品牌一律由界面弹窗人工选择确认。
    返回 (None, source, candidates)。"""
    if not poc_stock:
        return None, "无历史", []
    b = lookup_poc_brand(poc_stock, batch)
    if b:
        return None, "批号历史(仅候选，需人工确认)", [b]
    return None, "无历史（禁止按规格/光学特征推断）", []


def diff_balance(balance_rows, poc_stock: dict, tol_pieces: float = 0.01, tol_weight: float = 0.02):
    """表格结存 vs POC 库存对比。

    poc_stock: {批号: {"pieces": float, "weight": float}}
    返回差异 list：表 - POC。diff_pieces>0 表示 POC 少、需其他入库补；<0 表示 POC 多、需其他出库调减。
    """
    out = []
    # 表内同批号可能按等级拆成多行，先按批号合计，再与 POC 比对
    agg = {}
    table_batches = set()
    for x in balance_rows:
        b = x["batch_no"]
        table_batches.add(b)
        if b not in agg:
            agg[b] = dict(x)
        else:
            agg[b]["pieces"] = round((agg[b].get("pieces") or 0) + (x.get("pieces") or 0), 2)
            agg[b]["weight"] = round((agg[b].get("weight") or 0) + (x.get("weight") or 0), 2)

    for x in agg.values():
        batch = x["batch_no"]
        poc = poc_stock.get(batch)
        t_pcs, t_wt = x["pieces"], x["weight"]
        if poc is None:
            p_pcs, p_wt = None, None
            d_pcs, d_wt = t_pcs, t_wt
            note = "POC 无此批号"
        else:
            p_pcs, p_wt = poc.get("pieces"), poc.get("weight")
            d_pcs = round((t_pcs or 0) - (p_pcs or 0), 2)
            d_wt = round((t_wt or 0) - (p_wt or 0), 2)
            note = ""

        if abs(d_pcs) <= tol_pieces and abs(d_wt) <= tol_weight:
            direction = "一致"
        elif d_pcs > tol_pieces:
            direction = "其他入库(补入)"
        elif d_pcs < -tol_pieces:
            direction = "其他出库(调减)"
        else:
            direction = "重量尾差" if abs(d_wt) > tol_weight else "一致"

        out.append({
            "batch_no": batch, "brand": x["brand"], "spec": x["spec"], "grade": x["grade"],
            "table_pieces": t_pcs, "table_weight": t_wt,
            "poc_pieces": p_pcs, "poc_weight": p_wt,
            "diff_pieces": d_pcs, "diff_weight": d_wt,
            "direction": direction, "note": note or x["remark"],
        })

    # POC 有、表格结存无的批号（表格漏列或今日新增），单列提示调减
    for b, v in poc_stock.items():
        if b in table_batches:
            continue
        p_pcs, p_wt = v.get("pieces", 0.0), v.get("weight", 0.0)
        d_pcs = round(-(p_pcs or 0), 2)
        d_wt = round(-(p_wt or 0), 2)
        if abs(p_pcs or 0) <= tol_pieces and abs(p_wt or 0) <= tol_weight:
            direction = "重量尾差"
        else:
            direction = "其他出库(调减)"
        out.append({
            "batch_no": b, "brand": v.get("brand", ""), "spec": v.get("spec", ""),
            "grade": v.get("grade", ""), "warehouse": v.get("warehouse", ""),
            "name": v.get("name", ""),
            "table_pieces": None, "table_weight": None,
            "poc_pieces": p_pcs, "poc_weight": p_wt,
            "diff_pieces": d_pcs, "diff_weight": d_wt,
            "direction": direction, "note": "表格无此批号",
            # 逐行档案（同批号可能多等级）：开单时按行补全 品牌/规格/等级/仓库，全额调减到 0
            "poc_rows": v.get("rows", []),
        })
    return out


def is_fixed_weight_grade(grade: str) -> bool:
    """定重档（AA/AAA，含『试AA』『过AA』写法）：重量按 件数×单件重 定重，补平不按表格结存覆写。"""
    g = re.sub(r"\s+", "", str(grade or "")).upper()
    g = re.sub(r"^[试过]+|[试过]+$", "", g)
    return g in ("AA", "AAA")


def is_fixed_missing_weight(row: dict) -> bool:
    """定重档（AA/AAA）报表漏填重量（None/空/0）：允许只填件数，由 POC 按定重自动带出重量。"""
    if not isinstance(row, dict) or not is_fixed_weight_grade(row.get("grade")):
        return False
    w = row.get("weight")
    if w is None or str(w).strip() == "":
        return True
    try:
        return float(str(w).replace(",", "").strip()) <= 0
    except Exception:
        return True


def check_fixed_weight(balance_rows: list, poc_stock: dict, cfg: dict = None) -> list:
    """定重档单件重校验：核对表内『单包重量(S列)』与结存重量÷件数是否等于档案定重单件重。

    基准优先取 POC 导出表的『单件重』列；POC 无基准时兜底判断是否为整数/半整定重。

    状态优先级（可疑在前）：
      单包重量错误值  S 列是 #DIV/0!/#REF! 等公式错误
      单包重量缺失    S 列为空
      单包重量不符    表内单包重 ≠ 档案单件重（超容差）
      结存重不符      表内单包重正常，但 结存重÷件数 ≠ 档案单件重
      单件重非整定重(待核) 无 POC 基准，单件重非整数/半整数
      正常 / 正常(无POC基准)

    返回 list[dict]，可疑行排在前。
    """
    chk = (cfg or {}).get("fixed_weight_check", {})
    tol_pct = float(chk.get("tol_pct", 3.0))
    tol_abs = float(chk.get("tol_abs", 15.0))

    def _half_ok(unit):
        nearest = round(unit * 2) / 2
        return abs(unit - nearest) <= 0.02

    def _over_tol(a, b):
        if b is None or b <= 0:
            return False
        return abs(a - b) / b * 100.0 > tol_pct or abs(a - b) > tol_abs

    out = []
    for x in balance_rows:
        if not is_fixed_weight_grade(x.get("grade", "")):
            continue
        pieces = x.get("pieces")
        weight = x.get("weight")
        table_unit = (weight / pieces) if (pieces and pieces > 0 and weight is not None) else None
        poc = poc_stock.get(str(x["batch_no"]).upper())
        poc_unit = (poc or {}).get("unit_weight")

        pack_weight = x.get("pack_weight")
        pack_raw = (x.get("pack_raw") or "").strip()
        pack_is_error = pack_raw.startswith("#")

        # 纯表格自洽口径：基准单件重取表内单包重(S列)，且须为整定重。
        # 应有重量 = 件数 × 单包重；重量差 = 结存重 − 应有重（正=结存多，负=结存少）。
        unit = pack_weight if (pack_weight is not None and _half_ok(pack_weight)) else None
        expected_weight = (round(pieces * unit, 2)
                           if (pieces and pieces > 0 and unit and unit > 0) else None)
        weight_diff = (round(weight - expected_weight, 2)
                       if (expected_weight is not None and weight is not None) else None)

        status, reason = "正常", ""
        pack_dev_pct = table_dev_pct = None

        # 1) S 列公式错误 / 缺失
        if pack_is_error:
            status = "单包重量错误值"
            reason = f"S 列显示 {pack_raw}（件数为 0 时除零或引用错误，需清掉/重填）"
        elif pack_weight is None:
            status = "单包重量缺失"
            reason = (f"S 列内容『{pack_raw}』不是有效重量" if pack_raw else "S 列未填单包重量")
        elif not _half_ok(pack_weight):
            # 表内单包重本身不是整数/半整定重
            status = "单件重非整定重(待核)"
            reason = f"单包重 {pack_weight:.2f} 非整数/半整定重，待人工核对"
        else:
            # 表内单包重为整定重：核对结存重是否 = 件数 × 单包重
            if table_unit is not None and _over_tol(table_unit, pack_weight):
                table_dev_pct = (table_unit - pack_weight) / pack_weight * 100.0
                diff_txt = f"，应有重 {expected_weight:.2f}，差 {weight_diff:+.2f}" if weight_diff is not None else ""
                status = "结存重不符"
                reason = (f"单包重 {pack_weight:.2f}，但结存重÷件数={table_unit:.2f}"
                          f"（偏差 {table_dev_pct:+.1f}%）{diff_txt}，结存重量可能录错")
            else:
                status = "正常"
                reason = f"单包重 {pack_weight:.2f}，结存重量与件数×单包重相符"
            # POC 档案单件重仅作参考附注，不作为判定基准
            if poc_unit is not None and poc_unit > 0 and _over_tol(pack_weight, poc_unit):
                pack_dev_pct = (pack_weight - poc_unit) / poc_unit * 100.0
                reason += f"；档案单件重 {poc_unit:.2f}，表内单包或填错"

        out.append({
            "batch_no": x["batch_no"], "brand": x.get("brand", ""),
            "spec": x.get("spec", ""), "grade": x.get("grade", ""),
            "pieces": pieces, "weight": weight,
            "table_unit": round(table_unit, 2) if table_unit is not None else None,
            "pack_weight": pack_weight, "pack_raw": pack_raw,
            "poc_unit": poc_unit,
            "expected_weight": expected_weight, "weight_diff": weight_diff,
            "pack_dev_pct": round(pack_dev_pct, 2) if pack_dev_pct is not None else None,
            "table_dev_pct": round(table_dev_pct, 2) if table_dev_pct is not None else None,
            "status": status, "reason": reason,
        })

    # 可疑在前，正常在后；组内按可疑程度排序
    def _rank(r):
        order = {"单包重量错误值": 0, "单包重量不符": 1, "单包重量缺失": 2,
                 "结存重不符": 3, "单件重非整定重(待核)": 4}
        return order.get(r["status"], 5)

    out.sort(key=lambda r: (_rank(r), -(abs(r["pack_weight"] or 0) - abs(r["poc_unit"] or 0))))
    return out


def fixed_pack_weight(pieces, weight, tol: float = 0.02):
    """按 重量÷件数 是否为整数判定定重。

    整数（容差 tol）→ 返回该整数作为单包重（定重档）；
    非整数 → 返回 None（非定重，重量按实际值，不按单件重×件数推算）。
    件数/重量缺失或为 0 时也返回 None。
    """
    p = to_number(pieces)
    w = to_number(weight)
    if not p or not w or p <= 0 or w <= 0:
        return None
    unit = w / p
    nearest = round(unit)
    if nearest <= 0:
        return None
    return float(nearest) if abs(unit - nearest) <= tol else None


def build_adjust_list(diff_rows):
    """把差异行转成待补平明细，分两个方向。

    - 其他入库(补入)：表结存 > POC，POC 少货，需补入 → inbound。
    - 其他出库(调减)：表结存 < POC，POC 多货，需调出 → outbound。
    数量取件差/重差绝对值；POC 独有的批号（表格无此批号，账外批次）按 POC 结存
    件数/重量全额出清到 0，并自动带回 POC 库存档案里的 品牌/规格/等级/仓库/存货名称；
    POC 件数为 0 但仍有重量的行（如 E-726080072C）同样全额调减（weight_only=True）。
    定重判定：用 重量÷件数 是否为整数判断（不看等级），整数即定重并记下单包重。
    返回 {"inbound": [...], "outbound": [...]}。
    """
    inbound, outbound = [], []

    def _mk(d, pieces, weight, brand, spec, grade, poc_only, warehouse="", name=""):
        pieces = round(float(pieces or 0), 2)
        weight = round(float(weight or 0), 2)
        unit = fixed_pack_weight(pieces, weight)
        offbook = bool(poc_only and d["direction"] == "其他出库(调减)")
        return {
            "batch_no": d["batch_no"], "brand": brand or "",
            "spec": spec or "", "grade": grade or "",
            "warehouse": warehouse or "", "name": name or "",
            "pieces": pieces, "weight": weight,
            "note": d.get("note", ""),
            "fixed_weight": unit is not None,
            "pack_weight": unit,
            "poc_only": bool(poc_only),
            "offbook": offbook,
            "weight_only": bool(offbook and pieces <= 0.01 and weight > 0.02),
        }

    for d in diff_rows:
        poc_only = d.get("note", "") == "表格无此批号"
        if d["direction"] == "其他出库(调减)" and poc_only:
            rows = d.get("poc_rows") or []
            # 同批号多等级/多行：逐行出一条，保证每条都能在 POC 存货参照里唯一匹配
            if len(rows) > 1:
                added = 0
                for rr in rows:
                    pcs = round(float(rr.get("pieces") or 0), 2)
                    wt = round(float(rr.get("weight") or 0), 2)
                    if pcs <= 0.01 and wt <= 0.02:
                        continue
                    outbound.append(_mk(d, pcs, wt, rr.get("brand"), rr.get("spec"),
                                        rr.get("grade"), True, rr.get("warehouse"), rr.get("name")))
                    added += 1
                if added:
                    continue
            r0 = rows[0] if rows else {}
            if r0.get("pieces") is not None:
                pieces = round(float(r0.get("pieces") or 0), 2)
            elif d.get("poc_pieces") is not None:
                pieces = round(float(d.get("poc_pieces") or 0), 2)
            else:
                pieces = round(abs(d.get("diff_pieces") or 0), 2)
            if r0.get("weight") is not None:
                weight = round(float(r0.get("weight") or 0), 2)
            elif d.get("poc_weight") is not None:
                weight = round(float(d.get("poc_weight") or 0), 2)
            else:
                weight = round(abs(d.get("diff_weight") or 0), 2)
            if pieces <= 0.01 and weight <= 0.02:
                continue
            outbound.append(_mk(
                d, pieces, weight,
                d.get("brand") or r0.get("brand", ""),
                d.get("spec") or r0.get("spec", ""),
                d.get("grade") or r0.get("grade", ""),
                True, d.get("warehouse") or r0.get("warehouse", ""), r0.get("name", "")))
            continue

        pieces = round(abs(d["diff_pieces"] or 0), 2)
        weight = round(abs(d["diff_weight"] or 0), 2)
        item = _mk(d, pieces, weight, d.get("brand", ""), d.get("spec", ""),
                   d.get("grade", ""), poc_only, d.get("warehouse", ""), d.get("name", ""))
        if d["direction"] == "其他入库(补入)":
            inbound.append(item)
        elif d["direction"] == "其他出库(调减)":
            outbound.append(item)
    return {"inbound": inbound, "outbound": outbound}



def group_summary(rows):
    """按归属（供应商/仓库/领用）分组汇总。"""
    groups = {}
    for x in rows:
        if x["kind"] == "purchase":
            key = x.get("supplier") or f"⚠待核实:{x['brand']}"
        elif x["kind"] == "transfer":
            key = x.get("warehouse") or f"⚠待核实:{x['remark']}"
        else:
            key = "领用出库"
        groups.setdefault(key, []).append(x)
    out = []
    for g, lst in groups.items():
        n, pcs, wt = summarize(lst)
        out.append((g, n, pcs, wt))
    out.sort(key=lambda z: z[0])
    return out


def export_checklist(rows, path: str, direction: str):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if direction == "all":
            w.writerow(["表内行", "方向", "品牌", "规格", "等级", "批号", "件数", "重量", "备注"])
            for x in rows:
                w.writerow([x["row"], KIND_TITLE.get(x["kind"], x["kind"]), x["brand"], x["spec"],
                            x["grade"], x["batch_no"], x["pieces"], x["weight"], x["remark"]])
        elif direction == "inbound_mixed":
            w.writerow(["表内行", "类别", "供应商/调出仓", "品牌原文", "规格", "等级", "批号",
                        "件数", "重量", "备注"])
            for x in rows:
                who = (x.get("supplier") or x.get("warehouse") or "待核实")
                w.writerow([x["row"], KIND_TITLE.get(x["kind"], x["kind"]), who, x["brand"], x["spec"],
                            x["grade"], x["batch_no"], x["pieces"], x["weight"], x["remark"]])
        elif direction == "outbound":
            w.writerow(["表内行", "类别", "品牌", "规格", "等级", "批号", "件数", "重量", "备注"])
            for x in rows:
                w.writerow([x["row"], x["kind"], x["brand"], x["spec"], x["grade"],
                             x["batch_no"], x["pieces"], x["weight"], x["remark"]])
        elif direction == "inbound_purchase":
            w.writerow(["表内行", "供应商", "品牌原文", "规格", "等级", "批号", "件数", "重量", "备注"])
            for x in rows:
                w.writerow([x["row"], x.get("supplier") or "待核实", x["brand"], x["spec"],
                            x["grade"], x["batch_no"], x["pieces"], x["weight"], x["remark"]])
        else:
            w.writerow(["表内行", "调出仓库", "品牌", "规格", "等级", "批号", "件数", "重量", "备注"])
            for x in rows:
                w.writerow([x["row"], x.get("warehouse") or "待核实", x["brand"], x["spec"],
                            x["grade"], x["batch_no"], x["pieces"], x["weight"], x["remark"]])
    return path


# ===== 领料申请单 × 库存报表 核对 =====

# 申请单厂家写法 → 报表厂家写法（别名归一；申请单带前缀/连接符，报表为简称）
REQUEST_BRAND_ALIAS = {
    "恒逸-高新": "恒逸高新",
    "恒逸聚合物": "石化聚合物",
    "桐昆-恒超": "恒超",
    "桐昆-恒邦": "恒邦(桐昆)",
    "桐昆-恒阳": "恒阳",
    "海宁-恒逸": "海宁恒逸",
    "太仓时代潮": "太仓时代",
}


def _norm_text(v):
    return re.sub(r"\s+", "", str(v or "")).upper()


def norm_brand(b):
    t = _norm_text(b)
    return REQUEST_BRAND_ALIAS.get(t, t)


def spec_nums(s):
    """规格抽数字序列归一：72/72 与 72dt/72f 都归为 (72, 72)。"""
    return tuple(re.findall(r"\d+", _norm_text(s)))


def _grade_match(a, b):
    if not a or not b:
        return True
    if a == b:
        return True
    if a.lstrip("试") == b.lstrip("试"):
        return True
    return ("AA" in a and "AA" in b)


# 申请单双栏列（0 基）：(产地, 规格, 批号, 等级, 申请件数)
_REQUEST_COLS = [
    (2, 3, 4, 5, 6),        # 左栏
    (11, 12, 13, 14, 15),   # 右栏
]


def _sheet_date_key(name):
    """页签名里的月日取排序键；支持 12.11 / 12-11 / 12月11日 / 12月11日(空格) 等写法。"""
    s = str(name)
    m = re.search(r"(\d{1,2})\s*[\.\-/月]\s*(\d{1,2})", s)
    if m:
        return (int(m.group(1)), int(m.group(2)))
    return (0, 0)


def latest_request_sheet(names):
    """申请单页签顺序不保证最新在首，按页签名里的日期取最新一个；无日期则回退首个。"""
    names = [n for n in (names or []) if str(n).strip()]
    if not names:
        return None
    best = max(names, key=lambda n: _sheet_date_key(n))
    if _sheet_date_key(best) == (0, 0):
        return names[0]
    return best


def list_request_sheets(path):
    """列出领料申请单的日期页签名。"""
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def read_request_rows(path, sheet_name=None):
    """解析领料申请单（双栏：左 A-H、右 J-R），厂家合并格向下填充。

    返回 [{brand, spec, batch, grade, pieces, side, row}]，跳过表头与空批号。
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = wb.sheetnames
        ws = None
        if sheet_name:
            for n in names:
                if _norm_text(n) == _norm_text(sheet_name):
                    ws = wb[n]
                    break
        if ws is None:
            ws = wb[names[0]]
        rows = []
        last = [None, None]
        for r, row in enumerate(ws.iter_rows(min_row=4, values_only=True), 4):
            for k, (cb, cs, ct, cg, cp) in enumerate(_REQUEST_COLS):
                b = _norm_text(row[cb])
                s = _norm_text(row[cs])
                batch = _norm_text(row[ct])
                g = str(row[cg] or "").strip()
                if b:
                    last[k] = b
                cur = last[k]
                if not batch or batch == "批号":
                    continue
                if not cur:
                    continue
                rows.append({
                    "brand": cur, "spec": s, "batch": batch, "grade": g,
                    "pieces": to_number(row[cp]), "side": "左" if k == 0 else "右", "row": r,
                })
        return rows
    finally:
        wb.close()


def compare_request_stock(req_rows, cfg, sheet_name=None):
    """申请单每行对照库存报表当前页签分类：

    - matched          厂家+规格+批号+等级一致
    - batch_mismatch   厂家+规格在，但批号对不上（或批号等级都对不上）
    - grade_mismatch   厂家+规格、批号一致，等级对不上
    - missing          厂家+规格在报表查不到（库存暂无）
    - unused           反向：报表有结存、申请单里没有（库存闲着没被领用）

    返回 {"rows": [...], "summary": {...}}。
    """
    ws, wb = _load_ws(cfg, sheet_name)
    resolved = None
    try:
        resolved = getattr(ws, "_resolved_sheet", None)
        rep = {}
        lastb = ""
        start = cfg.get("data_start_row", 5)
        for r in range(start, ws.max_row + 1):
            bv = ws.cell(row=r, column=1).value
            bv = str(bv).strip() if bv is not None else ""
            if bv:
                lastb = bv
            b = lastb
            spec = ws.cell(row=r, column=2).value
            grade = ws.cell(row=r, column=3).value
            batch = _norm_text(ws.cell(row=r, column=4).value)
            if not batch or batch == "批号":
                continue
            k = (norm_brand(b), spec_nums(spec))
            d = rep.setdefault(k, {"batches": set(), "grades": set()})
            d["batches"].add(batch)
            d["grades"].add(str(grade or "").strip())
    finally:
        if wb is not None:
            wb.close()

    out = []
    for x in req_rows:
        k = (norm_brand(x["brand"]), spec_nums(x["spec"]))
        if k not in rep:
            status, note = "missing", "库存报表无此厂家+规格"
        else:
            rb = rep[k]
            b_ok = x["batch"] in rb["batches"]
            g_ok = any(_grade_match(x["grade"], g) for g in rb["grades"])
            if b_ok and g_ok:
                status, note = "matched", "库存一致"
            elif not b_ok and g_ok:
                status, note = "batch_mismatch", "批号与库存不一致，请核对"
            elif b_ok and not g_ok:
                status, note = "grade_mismatch", "等级与库存不一致，请核对"
            else:
                status, note = "batch_mismatch", "批号、等级均与库存不一致"
        out.append({**x, "status": status, "note": note})

    # 左右栏重复录入同一厂家+规格+批号：合并为一条，件数累加，
    # 等级不一致时注明；状态取更严重的一类（库存无 > 待核 > 一致）。
    merged, order = {}, []
    severity = {"matched": 0, "batch_mismatch": 1, "grade_mismatch": 1, "missing": 2}
    for x in out:
        dk = (norm_brand(x["brand"]), spec_nums(x["spec"]), x["batch"])
        if dk not in merged:
            m = dict(x)
            m["_grades"] = [x["grade"]] if x["grade"] else []
            m["_sides"] = [x["side"]]
            merged[dk] = m
            order.append(dk)
        else:
            m = merged[dk]
            if isinstance(x.get("pieces"), (int, float)):
                m["pieces"] = (m["pieces"] or 0) + x["pieces"]
            if x["grade"] and x["grade"] not in m["_grades"]:
                m["_grades"].append(x["grade"])
            if x["side"] not in m["_sides"]:
                m["_sides"].append(x["side"])
            if severity[x["status"]] > severity[m["status"]]:
                m["status"], m["note"] = x["status"], x["note"]

    rows = []
    for dk in order:
        m = merged[dk]
        m["side"] = "/".join(m["_sides"])
        if len(m["_grades"]) > 1:
            g_txt = "/".join(m["_grades"])
            m["note"] = (m["note"] + "；" if m["note"] else "") + f"申请单内等级不一致: {g_txt}"
        rows.append({k: v for k, v in m.items() if not k.startswith("_")})
    out = rows

    # ---- 反向核对：报表有结存、申请单里没有的批号（库存闲着没被领用）----
    try:
        bal_rows = read_balance(cfg, resolved or sheet_name)
    except Exception:
        bal_rows = []
    req_idx = {}
    for x in req_rows:
        req_idx.setdefault((norm_brand(x["brand"]), spec_nums(x["spec"])), []).append(x)
    # 同规格 + 同批号的其他厂家写法：用于识别「其实领了，只是厂家名写法不同」
    by_spec_batch = {}
    for x in req_rows:
        by_spec_batch.setdefault((spec_nums(x["spec"]), x["batch"]), []).append(x)
    unused = []
    for it in bal_rows:
        key = (norm_brand(it["brand"]), spec_nums(it["spec"]))
        batch = _norm_text(it["batch_no"])
        used = any(
            x["batch"] == batch and _grade_match(x["grade"], it["grade"])
            for x in req_idx.get(key, []))
        if used:
            continue
        # 规格、批号都对得上，只有厂家名不同 → 疑似申请单厂家名填写差异
        alias_hits = by_spec_batch.get((key[1], batch)) or []
        stock_txt = f"结存 {it['pieces']:g} 件 / {it['weight']:g}"
        if alias_hits:
            names = []
            grades = []
            for x in alias_hits:
                b = str(x["brand"] or "").strip()
                if b and b not in names:
                    names.append(b)
                g = str(x["grade"] or "").strip()
                if g and g not in grades:
                    grades.append(g)
            note = (f"申请单里同批号记在厂家「{'、'.join(names)}」名下，"
                    f"规格批号都一致，疑似厂家名填写差异，建议核对；{stock_txt}")
            if grades and not any(_grade_match(g, it["grade"]) for g in grades):
                note += f"；等级申请单写作「{'/'.join(grades)}」"
            unused.append({
                "side": "—", "brand": it["brand"], "spec": it["spec"],
                "batch": it["batch_no"], "grade": it["grade"],
                "pieces": it["pieces"],
                "status": "unused_alias",
                "note": note,
            })
            continue
        unused.append({
            "side": "—", "brand": it["brand"], "spec": it["spec"],
            "batch": it["batch_no"], "grade": it["grade"],
            "pieces": it["pieces"],
            "status": "unused",
            "note": f"库存有、申请单未领用（{stock_txt}）",
        })
    out = out + unused

    n_alias = sum(1 for x in unused if x["status"] == "unused_alias")
    summary = {"total": len(rows), "matched": 0, "batch_mismatch": 0,
               "grade_mismatch": 0, "missing": 0,
               "unused": len(unused) - n_alias, "unused_alias": n_alias}
    for x in rows:
        summary[x["status"]] += 1
    return {"rows": out, "summary": summary}
