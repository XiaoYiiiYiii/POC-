# -*- coding: utf-8 -*-
"""POC 助手 - 当日录入台账（本地防重）。

记录「业务日期 + 批号 + 等级 → 单号 / 件数 / 重量」。用途：
1. 重开程序、重跑同一天时，先查台账就能跳过已录行，不必每次都连 POC；
2. 和 POC 实际回读互为双保险，防止 COM/网络异常时把已录当新增再开一张。
"""
import json
import os
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))

# 台账属于本机数据，放 data/ 并已在 .gitignore 中排除
try:
    from poc_paths import cfg as _cfg_path
except Exception:
    def _cfg_path(name, create=True):
        return os.path.join(HERE, name)

LEDGER = _cfg_path("poc_ledger.json")


def _norm_kind(kind: str) -> str:
    """把台账方向统一成大类：purchase（采购入库）/ transfer（调拨入库）/ outbound（领用、转出等出库）。
    台账必须按方向区分：同一业务日同一批号可能既有入库单又有领用出库单，不能互相判成“已录”。"""
    s = str(kind or "").strip().lower()
    if not s:
        return ""
    if s in ("purchase", "采购", "采购入库", "入", "入库"):
        return "purchase"
    if s in ("transfer", "调拨", "调拨入库", "转入"):
        return "transfer"
    if s in ("outbound", "out", "领用", "领用出库", "转出", "其它出库", "其他出库", "出", "出库"):
        return "outbound"
    return s


def _base_key(date: str, batch: str, grade: str = "") -> str:
    import re
    b = re.sub(r"\s+", "", str(batch or "")).upper()
    g = re.sub(r"\s+", "", str(grade or "")).upper().lstrip("试").rstrip("过")
    return f"{date}|{b}|{g}"


def _key(date: str, batch: str, grade: str = "", kind: str = "") -> str:
    base = _base_key(date, batch, grade)
    nk = _norm_kind(kind)
    return f"{base}|{nk}" if nk else base


def load() -> dict:
    try:
        with open(LEDGER, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save(data: dict) -> None:
    try:
        tmp = LEDGER + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, LEDGER)
    except Exception:
        pass


def get(date: str, batch: str, grade: str = "", kind: str = ""):
    """查台账：只返回与请求方向一致的记录；命中返回记录 dict，未命中返回 None。
    兼容旧版无方向的台账键：旧记录自身 kind 必须与本次请求方向一致才算命中
    （例如 12-20 的采购入库/调拨入库单 20IW... 绝不能被当成领用出库已录而跳过）。"""
    rows = (load().get("rows") or {})
    nk = _norm_kind(kind)
    if nk:
        rec = rows.get(_key(date, batch, grade, nk))
        if isinstance(rec, dict):
            return rec
        base = _base_key(date, batch, grade)
        # 旧键（date|batch|grade）无方向后缀：仅当记录自身 kind 同方向才命中
        old = rows.get(base)
        if isinstance(old, dict) and _norm_kind(old.get("kind")) == nk:
            return old
        # 同 base 下可能有多条不同方向的新格式记录
        for k, v in rows.items():
            if isinstance(v, dict) and k.startswith(base + "|") and _norm_kind(v.get("kind")) == nk:
                return v
        return None
    return rows.get(_key(date, batch, grade))


def day_rows(date: str) -> list:
    """某业务日已入账的全部记录。"""
    rows = (load().get("rows") or {})
    return [v for k, v in rows.items() if k.startswith(f"{date}|")]


def put(date: str, batch: str, grade: str, doc_no: str, pieces=0.0, weight=0.0,
        kind: str = "", note: str = "") -> None:
    """记一条（同一业务日期+批号+等级+方向只保留最新一条）。"""
    data = load()
    rows = data.setdefault("rows", {})
    nk = _norm_kind(kind)
    key = _key(date, batch, grade, nk)
    # 旧版无方向键若与本次方向一致，写入新键后顺手移除以避免同一记录两份
    if nk:
        legacy = _base_key(date, batch, grade)
        if legacy != key and isinstance(rows.get(legacy), dict) \
                and _norm_kind(rows[legacy].get("kind")) == nk:
            rows.pop(legacy, None)
    rows[key] = {
        "date": date, "batch": str(batch or "").strip(), "grade": str(grade or "").strip(),
        "doc_no": str(doc_no or "").strip(), "pieces": float(pieces or 0),
        "weight": float(weight or 0), "kind": nk or str(kind or "").strip(), "note": note,
        "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    data["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _save(data)


def drop(date: str, batch: str, grade: str = "", kind: str = "") -> int:
    """删除某业务日期+批号+等级+方向的一条台账记录（清理跨日污染），返回删除条数。"""
    data = load()
    rows = data.get("rows") or {}
    nk = _norm_kind(kind)
    base = _base_key(date, batch, grade)
    removed = 0
    for k in list(rows.keys()):
        rec = rows[k]
        if not isinstance(rec, dict):
            continue
        same_base = (k == base or k.startswith(base + "|"))
        if not same_base:
            # 键里日期/批号不同但记录字段一致（兼容旧写法）也清理
            same_base = (_base_key(rec.get("date", ""), rec.get("batch", ""), rec.get("grade", "")) == base)
        if not same_base:
            continue
        if nk and _norm_kind(rec.get("kind")) != nk:
            continue
        rows.pop(k, None)
        removed += 1
    if removed:
        data["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        _save(data)
    return removed


def put_many(date: str, items) -> int:
    """批量写入：items = [{batch, grade, doc_no, pieces, weight, kind}]。返回写入条数。"""
    n = 0
    for it in items or []:
        if not str(it.get("doc_no") or "").strip():
            continue
        put(date, it.get("batch"), it.get("grade"), it.get("doc_no"),
            it.get("pieces"), it.get("weight"), it.get("kind", ""), it.get("note", ""))
        n += 1
    return n