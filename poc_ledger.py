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


def _key(date: str, batch: str, grade: str = "") -> str:
    import re
    b = re.sub(r"\s+", "", str(batch or "")).upper()
    g = re.sub(r"\s+", "", str(grade or "")).upper().lstrip("试").rstrip("过")
    return f"{date}|{b}|{g}"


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


def get(date: str, batch: str, grade: str = ""):
    """查台账：命中返回记录 dict，未命中返回 None。"""
    return (load().get("rows") or {}).get(_key(date, batch, grade))


def day_rows(date: str) -> list:
    """某业务日已入账的全部记录。"""
    rows = (load().get("rows") or {})
    return [v for k, v in rows.items() if k.startswith(f"{date}|")]


def put(date: str, batch: str, grade: str, doc_no: str, pieces=0.0, weight=0.0,
        kind: str = "", note: str = "") -> None:
    """记一条（同一业务日期+批号+等级只保留最新一条）。"""
    data = load()
    data.setdefault("rows", {})
    data["rows"][_key(date, batch, grade)] = {
        "date": date, "batch": str(batch or "").strip(), "grade": str(grade or "").strip(),
        "doc_no": str(doc_no or "").strip(), "pieces": float(pieces or 0),
        "weight": float(weight or 0), "kind": kind, "note": note,
        "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    data["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _save(data)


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