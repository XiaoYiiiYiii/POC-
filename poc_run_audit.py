# -*- coding: utf-8 -*-
"""开录前实时查重、逐行配对核销与录后对账（纯逻辑，不碰 UI/COM）。

本模块只做数据判定，供 poc_assistant 调用，也便于离线单测：
- 状态归一：区分「审核通过 / 待审核（未审核/审核中/空）」；
- 逐行配对：同批号多行按「批号+件数+重量」一一核销，禁止一条 POC 明细被多行重复占用；
- 申报/实收对账：已录（含历史已存在）+ 本次新增 + 失败 + 待确认 = 申报总条数/件数/重量。
"""
import re
import unicodedata

import poc_list_ocr as _lo


# ==================== 单据状态归一 ====================
_APPROVED_WORDS = ("审核通过", "已审核", "审核完成", "已审")
_PENDING_WORDS = ("未审核", "待审核", "未审", "审核中", "待审", "草稿")
_INVALID_WORDS = ("作废", "删除", "关闭", "取消", "弃审", "反审")


def norm_text(v) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(v or ""))).upper()


def status_category(status) -> str:
    """返回 approved / pending / invalid / unknown。"""
    s = norm_text(status)
    if not s:
        return "pending"  # POC 列表未审核的单据状态列可能为空，按待审核处理
    if any(w in s for w in _INVALID_WORDS):
        return "invalid"
    if any(w in s for w in _PENDING_WORDS):
        return "pending"
    if any(w in s for w in _APPROVED_WORDS):
        return "approved"
    return "unknown"


def record_state_for_status(status) -> str:
    """把 POC 单据状态映射为清单行状态：已录·审核通过 / 已录·待审核。"""
    return "已录·审核通过" if status_category(status) == "approved" else "已录·待审核"


def is_recorded_state(state) -> bool:
    s = str(state or "")
    return s.startswith("已录")


def recorded_label(state) -> str:
    return str(state or "")


def status_matches_option(status, approve_selected: bool) -> bool:
    """所选保存/审核选项与 POC 单据状态是否一致。"""
    cat = status_category(status)
    if approve_selected:
        return cat == "approved"
    return cat == "pending"


# ==================== 批号/等级/数量 ====================
def norm_batch(v) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(v or ""))).upper()


def norm_grade(v) -> str:
    s = re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(v or ""))).upper()
    return s.replace("GRADE", "").replace("试", "").replace("过", "")


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _row_kind(x):
    return str(x.get("kind") or "").strip().lower()


def _detail_kind(d):
    return str(d.get("kind") or "").strip().lower()


def _kind_match(row, detail):
    rk, dk = _row_kind(row), _detail_kind(detail)
    if not rk or not dk:
        return True
    return rk == dk


def _grade_match(row, detail):
    if detail.get("grade_unknown"):
        return True
    dg = norm_grade(detail.get("grade"))
    if not dg:
        return True
    rg = norm_grade(row.get("grade"))
    if not rg:
        return True
    return rg == dg


def qty_equal_report_detail(row, detail) -> bool:
    """报表行与 POC 明细行件数/重量是否一致（复用 OCR 主通道的严格口径）。"""
    rp = _num(row.get("pieces"))
    rw = _num(row.get("weight"))
    dp = _num(detail.get("pieces"))
    dw = _num(detail.get("weight"))
    # AA 定重重量未填时只比件数
    try:
        import poc_core as _core
        if _core.is_fixed_missing_weight(row):
            return abs(rp - dp) <= 0.01 and dp > 0
    except Exception:
        pass
    try:
        return _lo.qty_equal(rp, rw, dp, dw)
    except Exception:
        return abs(rp - dp) <= 0.01 and abs(rw - dw) <= max(0.05, abs(rw) * 0.001)


def pair_report_to_poc(report_rows, details):
    """把报表行与 POC 明细逐行配对核销（同一明细只能被占用一次）。

    返回与 report_rows 等长的列表，每项：
      {"state": "recorded", "detail": d}
      {"state": "exception", "detail": d}   # 同批号有未核销 POC 明细但数量/重量对不上
      {"state": "new", "detail": None}
    """
    rows = list(report_rows or [])
    pool = [d for d in (details or []) if isinstance(d, dict) and str(d.get("batch") or "").strip()]
    used = [False] * len(pool)
    result = [{"state": "new", "detail": None} for _ in rows]

    def _same_batch(r, d):
        return norm_batch(r.get("batch_no") or r.get("batch")) == norm_batch(d.get("batch"))

    # 第一轮：严格三要素（批号 + 件数 + 重量）逐行核销
    for i, r in enumerate(rows):
        for j, d in enumerate(pool):
            if used[j]:
                continue
            if not _same_batch(r, d) or not _kind_match(r, d) or not _grade_match(r, d):
                continue
            if qty_equal_report_detail(r, d):
                used[j] = True
                result[i] = {"state": "recorded", "detail": d}
                break

    # 第二轮：同批号仍有未核销的 POC 明细，与剩余报表行一一配对 → 数量异常
    for i, r in enumerate(rows):
        if result[i]["state"] != "new":
            continue
        for j, d in enumerate(pool):
            if used[j]:
                continue
            if not _same_batch(r, d) or not _kind_match(r, d) or not _grade_match(r, d):
                continue
            used[j] = True
            result[i] = {"state": "exception", "detail": d}
            break
    return result


def classify_rows(rows, details):
    """给每行定位匹配结果：返回 {id(row): pair_result}。"""
    rows = list(rows or [])
    pairs = pair_report_to_poc(rows, details)
    return {id(r): p for r, p in zip(rows, pairs)}


# ==================== 申报清单与确认框预览 ====================
def category_of_state(x):
    """单行归类：existing / new / failed / pending。"""
    if x.get("run_category") in ("existing", "new", "failed", "pending"):
        return x["run_category"]
    st = str(x.get("record_state") or "")
    if is_recorded_state(st):
        return "existing"
    if st == "新增":
        return "new"
    if st in ("失败", "建档失败"):
        return "failed"
    return "pending"


def sum_rows(rows):
    rows = list(rows or [])
    return {
        "count": len(rows),
        "pieces": round(sum(_num(x.get("pieces")) for x in rows), 4),
        "weight": round(sum(_num(x.get("weight")) for x in rows), 4),
    }


def preview_counts(rows):
    """确认框用的申报预览：新增 / 已存在跳过 / 待确认（条数+件数+重量）。"""
    rows = list(rows or [])
    existing, new, pending = [], [], []
    for x in rows:
        st = str(x.get("record_state") or "")
        if is_recorded_state(st):
            existing.append(x)
        elif st == "新增" and not x.get("brand_state") and not x.get("supplier_pending_block"):
            new.append(x)
        else:
            pending.append(x)
    return {
        "new": sum_rows(new), "existing": sum_rows(existing), "pending": sum_rows(pending),
        "total": sum_rows(rows),
    }


def build_manifest_scope(rows, limit=0):
    """确定本次申报范围：历史已存在 + 待确认 + 前 N 条待新增（limit<=0 全选）。

    返回 (selected_new_rows, manifest_rows)。limit 只截取待新增行；被截掉的新增行不计入本次申报。
    超过 limit 的待新增行仍留在界面上，不影响本次申报对账。
    """
    rows = list(rows or [])
    existing, pending, new = [], [], []
    for x in rows:
        st = str(x.get("record_state") or "")
        if is_recorded_state(st):
            existing.append(x)
        elif st == "新增" and not x.get("brand_state") and not x.get("supplier_pending_block"):
            new.append(x)
        else:
            pending.append(x)
    selected_new = new[:limit] if limit and limit > 0 else list(new)
    manifest_rows = existing + pending + selected_new
    return selected_new, manifest_rows


def detail_row_key(d):
    """POC 明细行身份键：方向|单号|批号|件数|重量（录后回读/新增明细基线比较共用）。"""
    if not isinstance(d, dict):
        return ""
    doc_no = str(d.get("doc_no") or "").strip()
    batch = norm_batch(d.get("batch") or d.get("batch_no"))
    if not doc_no or not batch:
        return ""
    kind = str(d.get("kind") or "").strip().lower()
    pcs = _num(d.get("pieces"))
    wt = _num(d.get("weight"))
    return "%s|%s|%s|%.4f|%.2f" % (
        kind, doc_no, batch, 0.0 if pcs is None else pcs, 0.0 if wt is None else wt)


def snapshot_detail_keys(details):
    """把当前 POC 明细列表压成可比较的多重集合键列表（用于识别录后新增/追加的明细行）。"""
    return [k for k in (detail_row_key(d) for d in (details or [])) if k]


def new_details_since(post_details, baseline_keys):
    """POC 录后明细减去录前基线（按多重集合差），返回本次实际新增/追加的明细行。
    支持原单弃审追加：单号仍是原单号，也会把新增的那几行识别出来。"""
    from collections import Counter
    base = Counter(list(baseline_keys or []))
    out = []
    for d in (post_details or []):
        key = detail_row_key(d)
        if not key:
            continue
        if base[key] > 0:
            base[key] -= 1
        else:
            out.append(d)
    return out


def make_manifest(rows, date="", key="", title="", flags=None, baseline_docs=None,
                  baseline_rows=None):
    rows = list(rows or [])
    for x in rows:
        x["run_category"] = ""
        x["pre_state"] = str(x.get("record_state") or "")
    s = sum_rows(rows)
    return {
        "date": date, "key": key, "title": title,
        "flags": dict(flags or {}),
        "rows": rows,
        "count": s["count"], "pieces": s["pieces"], "weight": s["weight"],
        "baseline_docs": {k: set(v or []) for k, v in (baseline_docs or {}).items()},
        "baseline_rows": list(baseline_rows or []),
    }


def reconcile_manifest(manifest_rows, manifest_totals=None):
    """按四类结果汇总并与申报数逐项核对。

    返回 {"ok", "sums": {category: {count,pieces,weight}}, "problems":[...], "diff_rows":[...]}
    """
    rows = list(manifest_rows or [])
    cats = {"existing": [], "new": [], "failed": [], "pending": []}
    problems, diff_rows = [], []
    for x in rows:
        c = x.get("run_category")
        if c not in cats:
            c = "pending"
            diff_rows.append(x)
            problems.append(f"行{x.get('row', '?')} 未落最终结果（按待确认统计）")
        cats[c].append(x)
    sums = {k: sum_rows(v) for k, v in cats.items()}
    total = sum_rows(rows)
    if manifest_totals:
        want = {
            "count": int(manifest_totals.get("count", 0)),
            "pieces": _num(manifest_totals.get("pieces")),
            "weight": _num(manifest_totals.get("weight")),
        }
    else:
        want = total
    # 合计恒等：四类之和必须等于申报数
    got_cnt = sum(s["count"] for s in sums.values())
    got_pcs = sum(_num(s["pieces"]) for s in sums.values())
    got_wt = sum(_num(s["weight"]) for s in sums.values())
    if got_cnt != want["count"]:
        problems.append(f"条数不平：分类合计 {got_cnt} ≠ 申报 {want['count']}")
    if abs(got_pcs - want["pieces"]) > 0.01:
        problems.append(f"件数不平：分类合计 {got_pcs:g} ≠ 申报 {want['pieces']:g}")
    if abs(got_wt - want["weight"]) > 0.01:
        problems.append(f"重量不平：分类合计 {got_wt:g} ≠ 申报 {want['weight']:g}")
    for x in rows:
        if not x.get("run_category"):
            diff_rows.append(x)
    # 去重
    seen, uniq = set(), []
    for x in diff_rows:
        if id(x) not in seen:
            seen.add(id(x))
            uniq.append(x)
    return {
        "ok": not problems,
        "sums": sums,
        "total": total,
        "want": want,
        "problems": problems,
        "diff_rows": uniq,
    }


def describe_row(x):
    return (f"行{x.get('row', '?')} {x.get('brand', '')} {x.get('spec', '')} "
            f"{x.get('batch_no', '')} {_num(x.get('pieces')):g}件/{_num(x.get('weight')):g}kg"
            f"（{x.get('record_state', '')}）")