# -*- coding: utf-8 -*-
"""POC 入库列表「截图 OCR」核对核心（纯图像/文本逻辑，不依赖界面点击）。

流程：
  1) 外部按表头列坐标裁剪出 单据号/供应商/规格/批号/件数/重量/单据状态 7 列，
     分别 OCR（视觉引擎见 poc_docgrid.ocr_image）；
  2) 按行中心 y 聚合各列文本 → 每行字段 + 每字段置信度；
  3) 批号与数字做形近字/小数点/千分位校正（批号优先按报表已知批号做形近匹配，
     数字只做通用 OCR 字符纠正，绝不按报表数值强行对齐）；
  4) 置信度低 / 批号被遮挡 / 数字解析失败的字段打 fallback 标记，由调用方只对这些行
     回退「点详情精确回读」。

本模块只返回结构化结果，不落盘；截图保存/销毁策略由调用方处理。
"""
from __future__ import annotations

import re
import unicodedata
from difflib import SequenceMatcher

# 字段置信度阈值：低于此值标记回退详情
TEXT_CONF_MIN = 0.80
NUM_CONF_MIN = 0.85

# 表头别名（采购入库列表 / 其它入库列表共用）
COLUMN_ALIASES = {
    "doc_no": ("单据号", "单号", "单据编号"),
    "supplier": ("供应商", "供货商", "厂家"),
    "spec": ("规格", "规格型号"),
    "batch": ("批号", "批次"),
    "pieces": ("件数", "数量"),
    "weight": ("重量",),
    "status": ("单据状态", "审核状态", "状态"),
}
REQUIRED_FIELDS = ("doc_no", "batch", "pieces", "weight", "status")
OPTIONAL_FIELDS = ("supplier", "spec")

# 数字 OCR 形近字（仅在数字解析时启用）
_NUM_CONFUSE = str.maketrans({
    "O": "0", "o": "0", "Q": "0", "D": "0",
    "I": "1", "l": "1", "|": "1", "i": "1", "!": "1",
    "S": "5", "s": "5", "B": "8", "Z": "2", "z": "2",
    ",": ",", "，": ",", ".": ".", "。": ".", "·": ".",
    "‘": ".", "’": ".", "'": ".", "٫": ".", " ": "",
})
# 批号形近字规范化（用于和已知批号比较是否“形近等价”）
_BATCH_CANON = str.maketrans({
    "O": "0", "Q": "0", "D": "0",
    "I": "1", "L": "1", "|": "1",
    "S": "5", "B": "8", "Z": "2", "G": "6",
})

_VALID_STATUS_WORDS = ("审核通过", "已审核", "未审核", "待审核", "审核中",
                       "作废", "已作废", "关闭", "已关闭", "删除", "已删除")

_WEIGHT_ABS_TOL = 0.05
_WEIGHT_REL_TOL = 0.001  # 0.1%，覆盖四舍五入误差；明显不符才判数量异常


def norm_text(v) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(v or ""))).upper()


def qty_equal(want_pieces, want_weight, got_pieces, got_weight) -> bool:
    """三要素中的件数/重量是否一致（件数严格相等；重量容差 0.05kg 或 0.1%）。"""
    try:
        if got_pieces is None or want_pieces is None:
            return False
        if abs(float(got_pieces) - float(want_pieces)) > 1e-6:
            return False
    except Exception:
        return False
    try:
        ww = float(want_weight) if want_weight is not None else None
        if ww is None or ww <= 0:
            return True
        if got_weight is None:
            return False
        gw = float(got_weight)
        return abs(gw - ww) <= max(_WEIGHT_ABS_TOL, _WEIGHT_REL_TOL * abs(ww))
    except Exception:
        return False


def _levenshtein(a: str, b: str) -> int:
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    if len(a) < len(b):
        a, b = b, a
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def _batch_canon(s: str) -> str:
    return norm_text(s).translate(_BATCH_CANON)


def parse_doc_no(raw: str, conf: float, expected_date: str = ""):
    """单据号纠正：20IW + 12 位数字（年月日 + 流水）。返回 (value, conf, corrected, ok, note)。"""
    s = norm_text(raw)
    if not s:
        return "", 0.0, False, False, "空"
    orig = s
    corrected = False
    # 常见前缀误读：IV / 1W / 1V → IW
    if len(s) >= 6 and s[:2] == "20" and s[2:4] != "IW":
        if s[2:4] in ("IV", "1W", "1V", "IW"):
            s = s[:2] + "IW" + s[4:]
            corrected = True
        elif _levenshtein(_batch_canon(s[2:4]), _batch_canon("IW")) <= 1 and s[2:4].isalpha():
            s = s[:2] + "IW" + s[4:]
            corrected = True
    # 数字段形近字纠正（只在 20IW 之后处理）
    m = re.match(r"^(20[A-Z]{2})([A-Z0-9]{12,14})$", s)
    if m:
        prefix, tail = m.group(1), m.group(2)
        tail2 = tail.translate(_BATCH_CANON)
        # 数字段只应含数字
        if tail2 != tail:
            corrected = True
        s = prefix + tail2
    ok = bool(re.fullmatch(r"20IW\d{12}", s))
    note = ""
    if ok and expected_date:
        d8 = expected_date.replace("-", "")
        if s[4:12] != d8:
            note = f"单据日期{s[4:8]}-{s[8:10]}-{s[10:12]}≠业务日期"
            ok = False
    if not ok:
        return s or orig, max(0.0, conf * 0.5), corrected, False, note or "格式不符"
    return s, (conf * 0.92 if corrected else conf), corrected, True, note


def correct_batch(raw: str, conf: float, known_batches=None):
    """批号纠正：先做规范化，再按报表已知批号做形近/编辑距离匹配。
    返回 (value, conf, corrected, doubt_note)。doubt_note 非空表示存疑需要回退详情。"""
    s = norm_text(raw)
    if not s:
        return "", 0.0, False, "批号为空/被遮挡"
    # 基础清理：引号、奇怪标点
    s = s.replace("—", "-").replace("–", "-").replace("_", "-").replace(" ", "")
    s = re.sub(r"[^0-9A-Z\-/\.]", "", s)
    if not s:
        return "", 0.0, False, "批号为空/被遮挡"
    known = []
    for k in (known_batches or []):
        nk = norm_text(k)
        if nk and nk not in known:
            known.append(nk)
    if s in known:
        return s, conf, False, ""
    if known:
        best = None
        for cand in known:
            # 形近等价（0/O, 1/I/L, 5/S, 8/B, 2/Z 等）
            if _batch_canon(s) == _batch_canon(cand):
                score = (0, abs(len(s) - len(cand)))
            else:
                d = _levenshtein(s, cand)
                allow = 1 if len(cand) <= 10 else 2
                if d > allow:
                    continue
                ratio = SequenceMatcher(None, _batch_canon(s), _batch_canon(cand)).ratio()
                if ratio < 0.72:
                    continue
                score = (1, d)
            if best is None or score < best[0]:
                best = (score, cand)
        if best is not None:
            # 唯一匹配才采用；多个同分候选则视为存疑
            tied = []
            for cand in known:
                if _batch_canon(s) == _batch_canon(cand) or _levenshtein(s, cand) <= (1 if len(cand) <= 10 else 2):
                    tied.append(cand)
            if len(tied) == 1:
                cand = best[1]
                new_conf = conf * 0.92 if _batch_canon(s) == _batch_canon(cand) else conf * 0.82
                return cand, new_conf, True, ""
            return s, conf * 0.6, False, f"批号形近多个候选（{len(tied)} 个）"
    # 无已知批号：只做保守的“数字之间夹杂 O/I”纠正，不乱改字母
    s2 = re.sub(r"(?<=\d)O(?=\d)", "0", s)
    s2 = re.sub(r"(?<=\d)[Il|](?=\d)", "1", s2)
    # 合法批号应同时有字母和数字，长度 >= 4
    ok_shape = len(s2) >= 4 and bool(re.search(r"[A-Z]", s2)) and bool(re.search(r"\d", s2))
    note = ""
    if not ok_shape:
        note = "批号格式异常/可能被遮挡"
    new_conf = conf * (0.85 if s2 != s else 1.0)
    if new_conf < TEXT_CONF_MIN and not note:
        note = "批号置信度低"
    return s2, new_conf, s2 != s, note


def parse_number(raw: str, conf: float, integer_hint: bool = False):
    """件数/重量数字解析 + OCR 形近字/小数点/千分位校正。返回 (value, conf, corrected, note)。"""
    s = unicodedata.normalize("NFKC", str(raw or "")).strip()
    if not s:
        return None, 0.0, False, "空"
    # 去掉单位与中文
    s = re.sub(r"(?i)(kg|kgs|千克|公斤|件|箱|pcs)", "", s)
    s = s.translate(_NUM_CONFUSE)
    s = s.replace(" ", "")
    if not s:
        return None, 0.0, False, "空"
    orig = s
    # 处理逗号/点：千分位 vs 小数点
    if "," in s and "." in s:
        s = s.replace(",", "")
    elif "," in s:
        if re.fullmatch(r"\d{1,3}(,\d{3})+", s):
            s = s.replace(",", "")
        elif s.count(",") == 1:
            left, right = s.split(",")
            if right.isdigit() and len(right) == 3 and 1 <= len(left) <= 3:
                # 千分位：1,234 → 1234（POC 金额/件数常见千分位）
                s = left + right
            elif right.isdigit():
                # 小数点被 OCR 读成逗号：29,00 → 29.00
                s = left + "." + right
            else:
                s = s.replace(",", "")
        else:
            s = s.replace(",", "")
    if s.count(".") > 1:
        parts = s.split(".")
        if all(p.isdigit() and len(p) == 3 for p in parts[1:]) and 1 <= len(parts[0]) <= 3:
            s = "".join(parts)  # 1.234.567 → 1234567
        else:
            # 多个小数点：取最后一个作小数点，之前的去掉（如 20.880.00 → 20880.00）
            s = "".join(parts[:-1]) + "." + parts[-1]
    s = s.strip(".")
    corrected = (s != orig)
    if not re.fullmatch(r"\d+(?:\.\d+)?", s or ""):
        return None, 0.0, corrected, "数字识别失败"
    try:
        v = float(s)
    except Exception:
        return None, 0.0, corrected, "数字识别失败"
    if integer_hint and abs(v - round(v)) > 1e-6:
        # 件数带奇怪小数：不擅自取整，交回退详情
        return v, max(0.0, conf * 0.7), corrected, "件数出现小数"
    new_conf = conf * (0.94 if corrected else 1.0)
    note = "" if new_conf >= NUM_CONF_MIN else "数字置信度低"
    return v, new_conf, corrected, note


def parse_status(raw: str, conf: float):
    s = norm_text(raw)
    if not s:
        return "", 0.0, False, "状态为空"
    best = ""
    for w in _VALID_STATUS_WORDS:
        if w in s:
            if len(w) > len(best):
                best = w
    if best:
        new_conf = conf if best in s and best == s else conf * 0.95
        return best, new_conf, False, ("" if new_conf >= TEXT_CONF_MIN else "状态置信度低")
    return s, conf * 0.7, True, "状态无法识别"


def parse_float_text(raw: str):
    """从『入库单共计：5张』『记录 1 of 5』等文本抽数字。"""
    s = unicodedata.normalize("NFKC", str(raw or ""))
    return [int(x) for x in re.findall(r"\d+", s)]


def parse_total_count(top_texts, bottom_texts=None):
    """从顶部『入库单共计：N张』与底部『记录 X of Y』解析总条数。
    返回 (total, top_total, bottom_total, raw)。"""
    top = None
    for t in top_texts or []:
        s = re.sub(r"\s+", "", str(t or ""))
        m = re.search(r"共计[^0-9]{0,6}(\d+)\s*[张条个]?", s)
        if m:
            top = int(m.group(1))
            break
    bottom = None
    for t in bottom_texts or []:
        s = re.sub(r"\s+", "", str(t or ""))
        m = re.search(r"记录?[^0-9]{0,3}(\d+)[^0-9A-Za-z]{0,4}(?:of|0f|OF|oF)[^0-9]{0,3}(\d+)", s, re.I)
        if not m:
            m = re.search(r"记录?[^0-9]{0,3}(\d+)\D+(\d+)", s)
        if m:
            bottom = int(m.group(2))
            break
    # 底部记录总数来自网格 Footer（与当前可见明细行一一对应），比顶部『入库单共计：N张』的 OCR 更可靠；
    # 顶部仅作辅助/日志提示，底部有值时一律优先用底部。
    total = bottom if bottom is not None else top
    return total, top, bottom, " | ".join([str(x) for x in (top_texts or []) + (bottom_texts or [])])


def match_header_columns(header_rects):
    """header_rects: [(name, x0, x1), ...]（同坐标系）。返回 {field: (x0, x1, name)}。"""
    out = {}
    cleaned = []
    for name, x0, x1 in header_rects or []:
        nm = re.sub(r"\s+", "", str(name or ""))
        cleaned.append((nm, float(x0), float(x1)))
    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            hit = next((c for c in cleaned if c[0] == alias), None)
            if hit is None:
                hit = next((c for c in cleaned if alias in c[0]), None)
            if hit is not None:
                out[field] = (hit[1], hit[2], hit[0])
                break
    return out


def ocr_column_strips(image, columns, data_y0: int, data_y1: int, ocr_fn=None):
    """按列裁剪并 OCR。columns: {field: (x0,x1,name)}；返回
    {field: [ {text, conf, cx, cy, x0, x1, col_x0, col_w} ]}（坐标为整图坐标）。"""
    if ocr_fn is None:
        from poc_docgrid import ocr_image as ocr_fn
    from PIL import ImageOps
    out = {}
    W, H = image.size
    y0 = max(0, int(data_y0))
    y1 = min(H, int(data_y1))
    for field, geo in (columns or {}).items():
        x0, x1 = int(geo[0]), int(geo[1])
        x0, x1 = max(0, x0), min(W, x1)
        if x1 - x0 < 4 or y1 - y0 < 4:
            out[field] = []
            continue
        crop = image.crop((x0, y0, x1, y1))
        try:
            crop = ImageOps.grayscale(crop)
        except Exception:
            crop = crop.convert("L")
        try:
            items = ocr_fn(crop) or []
        except Exception:
            items = []
        col_items = []
        for it in items:
            try:
                text, box, conf = it[0], it[1], float(it[2])
                ys = [p[1] for p in box]
                xs = [p[0] for p in box]
                col_items.append({
                    "text": str(text or "").strip(),
                    "conf": conf,
                    "x0": x0 + min(xs), "x1": x0 + max(xs),
                    "y0": y0 + min(ys), "y1": y0 + max(ys),
                    "cx": x0 + (min(xs) + max(xs)) / 2.0,
                    "cy": y0 + (min(ys) + max(ys)) / 2.0,
                    "col_x0": x0, "col_w": x1 - x0,
                    "rel_x0": min(xs), "rel_x1": max(xs),
                })
            except Exception:
                continue
        out[field] = [it for it in col_items if it["text"]]
    return out


def _merge_text_fragments(items):
    """同一单元格被 OCR 拆成多段时合并：按 x 排序拼接。返回 (text, conf, box(x0,x1,y0,y1))."""
    items = sorted(items, key=lambda z: z["x0"])
    if len(items) == 1:
        it = items[0]
        return it["text"], it["conf"], (it["x0"], it["x1"], it["y0"], it["y1"])
    txt = ""
    last_x = None
    for it in items:
        if last_x is not None and it["x0"] - last_x > 18:
            txt += " "
        txt += it["text"]
        last_x = it["x1"]
    conf = min(z["conf"] for z in items)
    return txt, conf, (min(z["x0"] for z in items), max(z["x1"] for z in items),
                       min(z["y0"] for z in items), max(z["y1"] for z in items))


def group_rows(column_items, columns, known_batches=None, expected_date="",
               row_gap: float = 12.0):
    """把各列 OCR 片段按行中心聚合，解析字段并打置信度/存疑标记。"""
    all_items = []
    for field, items in (column_items or {}).items():
        for it in items:
            it2 = dict(it)
            it2["_field"] = field
            all_items.append(it2)
    if not all_items:
        return []
    all_items.sort(key=lambda z: z["cy"])
    clusters = []
    cur = [all_items[0]]
    cur_sum = all_items[0]["cy"]
    for it in all_items[1:]:
        mean = cur_sum / len(cur)
        if abs(it["cy"] - mean) <= row_gap:
            cur.append(it)
            cur_sum += it["cy"]
        else:
            clusters.append(cur)
            cur = [it]
            cur_sum = it["cy"]
    clusters.append(cur)

    rows = []
    for cl in clusters:
        by_field = {}
        for it in cl:
            by_field.setdefault(it["_field"], []).append(it)
        # 丢弃明显不是数据行的零碎（没有单号/批号/件数/重量任何一个）
        if not any(k in by_field for k in ("doc_no", "batch", "pieces", "weight")):
            continue
        # 每列取值
        picked = {}
        for field, items in by_field.items():
            if field in ("pieces", "weight"):
                # 数字列若同格多段，优先含数字且长度最长、置信度高者
                items2 = sorted(items, key=lambda z: (
                    -sum(c.isdigit() for c in z["text"]), z["conf"], len(z["text"])), reverse=True)
                best = items2[0]
                picked[field] = (best["text"], best["conf"], (best["x0"], best["x1"], best["y0"], best["y1"]))
            else:
                picked[field] = _merge_text_fragments(items)
        # 跳过“合计”行等误入数据区的行（无单号无批号只有数字）
        if "doc_no" not in picked and "batch" not in picked:
            continue

        confs = {}
        notes = []
        fallback = False
        fallback_reasons = []
        raw_map = {f: v[0] for f, v in picked.items()}

        # doc_no
        doc_raw, doc_conf, doc_box = picked.get("doc_no", ("", 0.0, (0, 0, 0, 0)))
        doc_no, doc_c, doc_corr, doc_ok, doc_note = parse_doc_no(doc_raw, doc_conf, expected_date)
        confs["doc_no"] = doc_c
        if doc_note:
            notes.append(f"单号:{doc_note}")
        if not doc_ok or doc_c < TEXT_CONF_MIN:
            fallback = True
            fallback_reasons.append("单号存疑")

        # batch
        bat_raw, bat_conf, bat_box = picked.get("batch", ("", 0.0, (0, 0, 0, 0)))
        batch, bat_c, bat_corr, bat_note = correct_batch(bat_raw, bat_conf, known_batches)
        # 遮挡判定：批号列没读到 / 贴边裁切 / 含有省略或星号
        bat_geo = (columns or {}).get("batch")
        occluded = False
        if not bat_raw:
            occluded = True
            bat_note = "批号被遮挡/未识别"
        elif bat_geo is not None:
            colx0, colx1 = float(bat_geo[0]), float(bat_geo[1])
            bw = max(1.0, colx1 - colx0)
            if (bat_box[0] - colx0) <= 1.5 or (colx1 - bat_box[1]) <= 1.5:
                # 文本贴到列边界：可能被遮挡/裁切
                if len(bat_raw) >= 4:
                    occluded = True
        if any(ch in bat_raw for ch in ("…", "*")) or "..." in bat_raw or "??" in bat_raw:
            occluded = True
        if occluded:
            bat_note = bat_note or "批号被遮挡/贴边裁切"
        confs["batch"] = bat_c
        if bat_note:
            notes.append(f"批号:{bat_note}")
        if bat_note or bat_c < TEXT_CONF_MIN or occluded:
            fallback = True
            fallback_reasons.append("批号存疑/遮挡")

        # pieces / weight
        pc_raw, pc_conf, _ = picked.get("pieces", ("", 0.0, (0, 0, 0, 0)))
        pieces, pc_c, pc_corr, pc_note = parse_number(pc_raw, pc_conf, integer_hint=True)
        confs["pieces"] = pc_c
        if pc_note:
            notes.append(f"件数:{pc_note}")
        if pieces is None or pc_c < NUM_CONF_MIN:
            fallback = True
            fallback_reasons.append("件数置信度低" if pieces is not None else "件数识别失败")
        w_raw, w_conf, _ = picked.get("weight", ("", 0.0, (0, 0, 0, 0)))
        weight, w_c, w_corr, w_note = parse_number(w_raw, w_conf, integer_hint=False)
        confs["weight"] = w_c
        if w_note:
            notes.append(f"重量:{w_note}")
        if weight is None or w_c < NUM_CONF_MIN:
            fallback = True
            fallback_reasons.append("重量置信度低" if weight is not None else "重量识别失败")

        # status
        st_raw, st_conf, _ = picked.get("status", ("", 0.0, (0, 0, 0, 0)))
        status, st_c, st_corr, st_note = parse_status(st_raw, st_conf)
        confs["status"] = st_c
        if st_note:
            notes.append(f"状态:{st_note}")
        if not status or st_c < TEXT_CONF_MIN:
            fallback = True
            fallback_reasons.append("状态存疑")

        # supplier / spec（可选列）
        supplier = spec = ""
        for field in ("supplier", "spec"):
            if field in picked:
                raw_v, c_v, _ = picked[field]
                if field == "supplier":
                    supplier = re.sub(r"\s+", "", raw_v)
                else:
                    spec = re.sub(r"\s+", "", raw_v)
                c2 = c_v
                if c2 < TEXT_CONF_MIN:
                    fallback = True
                    fallback_reasons.append(f"{field}置信度低")
                confs[field] = c2

        void = any(w in status for w in ("作废", "删除", "关闭"))
        row = {
            "doc_no": doc_no,
            "supplier": supplier,
            "spec": spec,
            "batch": batch,
            "pieces": pieces,
            "weight": weight,
            "status": status,
            "void": void,
            "conf": confs,
            "min_conf": min(confs.values()) if confs else 0.0,
            "notes": notes,
            "raw": raw_map,
            "corrected": {"doc_no": doc_corr, "batch": bat_corr, "pieces": pc_corr, "weight": w_corr},
            "fallback": bool(fallback),
            "fallback_reasons": sorted(set(fallback_reasons)),
            "cy": round(sum(it["cy"] for it in cl) / len(cl), 1),
        }
        rows.append(row)
    rows.sort(key=lambda r: r["cy"])
    return rows


def merge_screen_rows(acc, new_rows):
    """多屏 OCR 结果按「单号+批号+件数+重量」去重合并（同单多行不会被误并）。"""
    seen = set()
    out = []
    for r in list(acc) + list(new_rows or []):
        key = (norm_text(r.get("doc_no")), norm_text(r.get("batch")),
               r.get("pieces"), r.get("weight"))
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out


def summarize_page(rows, total_count, footer_pieces, footer_weight, query_problems=None):
    """整页交叉校验：总条数 + 底部合计件数/重量。返回 dict(page_ok, problems, ...)."""
    problems = list(query_problems or [])
    sum_p = sum(float(r.get("pieces") or 0) for r in rows)
    sum_w = sum(float(r.get("weight") or 0) for r in rows if r.get("weight") is not None)
    if total_count is None:
        problems.append("未读到列表总记录数")
        count_ok = False
    else:
        count_ok = (len(rows) == int(total_count))
        if not count_ok:
            problems.append(f"OCR 行数 {len(rows)} ≠ 列表总记录数 {total_count}")
    fp_ok = False
    fw_ok = False
    if footer_pieces is None:
        problems.append("底部合计件数未读到")
    else:
        fp_ok = abs(sum_p - float(footer_pieces)) <= 0.01
        if not fp_ok:
            problems.append(f"件数合计 OCR {sum_p:g} ≠ 底部合计 {float(footer_pieces):g}")
    if footer_weight is None:
        problems.append("底部合计重量未读到")
    else:
        fw_ok = abs(sum_w - float(footer_weight)) <= max(0.05, 0.0005 * abs(float(footer_weight)))
        if not fw_ok:
            problems.append(f"重量合计 OCR {sum_w:g} ≠ 底部合计 {float(footer_weight):g}")
    page_ok = bool(count_ok and fp_ok and fw_ok and not problems)
    return {
        "page_ok": page_ok,
        "problems": problems,
        "row_count": len(rows),
        "total_count": total_count,
        "sum_pieces": round(sum_p, 4),
        "sum_weight": round(sum_w, 4),
        "footer_pieces": footer_pieces,
        "footer_weight": footer_weight,
        "count_ok": count_ok,
        "pieces_ok": fp_ok,
        "weight_ok": fw_ok,
    }


def capture_window_image(hwnd):
    """PrintWindow 抓取窗口像素（不依赖前台/不被其它窗口遮挡，不落盘）。
    返回 PIL.Image(RGB)；失败抛异常。"""
    import ctypes
    import win32gui
    import win32ui
    from PIL import Image
    hwnd = int(hwnd)
    l, t, r, b = win32gui.GetWindowRect(hwnd)
    w, h = r - l, b - t
    if w <= 10 or h <= 10:
        raise RuntimeError(f"窗口尺寸异常: {w}x{h}")
    hwnd_dc = win32gui.GetWindowDC(hwnd)
    mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
    save_dc = mfc_dc.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    try:
        bmp.CreateCompatibleBitmap(mfc_dc, w, h)
        save_dc.SelectObject(bmp)
        ctypes.windll.user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), 2)  # PW_RENDERFULLCONTENT
        info = bmp.GetInfo()
        bits = bmp.GetBitmapBits(True)
        im = Image.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]), bits, "raw", "BGRX", 0, 1)
        im.load()
        return im
    finally:
        try:
            win32gui.DeleteObject(bmp.GetHandle())
        except Exception:
            pass
        try:
            save_dc.DeleteDC()
            mfc_dc.DeleteDC()
            win32gui.ReleaseDC(hwnd, hwnd_dc)
        except Exception:
            pass


def ocr_strip(image, box, ocr_fn=None):
    """OCR 图片指定区域 (x0,y0,x1,y1)，返回 [(text, conf)]。"""
    if ocr_fn is None:
        from poc_docgrid import ocr_image as ocr_fn
    from PIL import ImageOps
    x0, y0, x1, y1 = [int(v) for v in box]
    W, H = image.size
    x0, x1 = max(0, x0), min(W, x1)
    y0, y1 = max(0, y0), min(H, y1)
    if x1 - x0 < 4 or y1 - y0 < 4:
        return []
    crop = image.crop((x0, y0, x1, y1))
    try:
        crop = ImageOps.grayscale(crop)
    except Exception:
        crop = crop.convert("L")
    out = []
    try:
        for it in (ocr_fn(crop) or []):
            try:
                out.append((str(it[0] or "").strip(), float(it[2])))
            except Exception:
                pass
    except Exception:
        pass
    return out


def row_brief(row):
    """日志用行摘要（只含文本结果，不含图片）。"""
    if not row:
        return ""
    conf = row.get("conf") or {}
    pc = conf.get("pieces")
    wc = conf.get("weight")
    bc = conf.get("batch")
    def _f(v):
        return "-" if v is None else f"{float(v):.2f}"
    return (f"{row.get('doc_no', '')} {row.get('batch', '')} "
            f"{row.get('pieces', '')}件/{_f(row.get('weight'))}kg "
            f"状态={row.get('status', '')} 置信度(批号={bc if bc is not None else '-'},"
            f"件数={pc if pc is not None else '-'},重量={wc if wc is not None else '-'})")