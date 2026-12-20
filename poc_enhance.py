# -*- coding: utf-8 -*-
"""POC 出入库助手 —— 增强能力模块（纯逻辑，不依赖界面/第三方库）

补齐 6 项能力，均独立于既有录入流程，主程序按需要调用，不改动已实测的写单代码：

1. OneClickRunner     全流程一键编排（读表→映射校验→录入→核对→报告），带可取消标志。
2. HeaderMapper       字段智能映射：自动识别 Excel 表头 ↔ 业务字段，可手工覆盖，
                      自动过滤空行/无效数据，输出未映射告警。
3. Checkpoint         断点续传：按「数据源+录入类型+批号+行号」记录已成功条目，
                      异常中断后再次运行只处理未完成的条目。
4. VerifyReport       结果回读核对 + 带明细 CSV 校验报告（成功/失败/不一致）。
5. OperationLog       操作日志永久落盘（时间/总条数/成功/失败/异常原因），按天滚动。
6. SpeedProfile       导入速度档位（慢/稳/快/极快），把档位换算成各步骤延时。

设计原则：任何一步失败都只降级、不抛出中断整个流程；所有文件读写用 utf-8-sig，
Excel 可直接打开中文不乱码；文件锁用 try/except 兜底，避免占用导致崩溃。
"""
from __future__ import annotations

import csv
import json
import os
import threading
import time
from datetime import datetime
from pathlib import Path

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(HERE, "_poc_data")
LOG_DIR = os.path.join(DATA_DIR, "logs")
CKPT_DIR = os.path.join(DATA_DIR, "checkpoints")
REPORT_DIR = os.path.join(DATA_DIR, "reports")

# 业务字段 ↔ 常见表头别名（识别表头时用；别名按归一化后匹配）
FIELD_ALIASES = {
    "brand":          ["品牌", "厂家", "供应商", "厂商", "牌子"],
    "spec":           ["规格", "型号", "支数", "规格型号"],
    "grade":          ["等级", "级别", "品级"],
    "batch_no":       ["批号", "批次", "批号/批次", " lot", "lot no"],
    "in_qty_pieces":  ["入库件数", "入库数量", "入库", "入件数", "进件数"],
    "in_weight":      ["入库重量", "入库重量kg", "入库公斤"],
    "out_qty_pieces": ["出库件数", "出库数量", "出库", "出件数", "领用件数"],
    "out_weight":     ["出库重量", "出库重量kg", "出库公斤"],
    "balance_pieces": ["结存件数", "结存数量", "结存", "库存件数"],
    "balance_weight": ["结存重量", "库存重量"],
    "pack_weight":    ["件重", "单件重", "包装重量", "每件重"],
    "remark":         ["备注", "说明", "摘要", "转出", "转入"],
}
REQUIRED_FIELDS = ("brand", "batch_no", "in_qty_pieces", "out_qty_pieces")
COL_LETTERS = [chr(i) for i in range(ord("A"), ord("Z") + 1)]


def _ensure_dir(path: str):
    try:
        os.makedirs(path, exist_ok=True)
    except OSError:
        pass


def norm(s) -> str:
    """表头归一化：去所有空白、全角括号转半角、转小写，便于宽松匹配。"""
    t = str(s or "").strip().lower()
    for a, b in (("（", "("), ("）", ")"), ("／", "/"), ("　", "")):
        t = t.replace(a, b)
    return "".join(t.split())


def col_letter_to_index(letter: str) -> int:
    """A→1, B→2, Z→26, AA→27；兼容已传数字的情况。"""
    if isinstance(letter, int):
        return letter
    s = str(letter or "").strip().upper()
    if not s:
        return 0
    if s.isdigit():
        return int(s)
    n = 0
    for ch in s:
        if not ("A" <= ch <= "Z"):
            break
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def index_to_col_letter(idx: int) -> str:
    s = ""
    while idx > 0:
        idx, r = divmod(idx - 1, 26)
        s = chr(ord("A") + r) + s
    return s


# ---------------------------------------------------------------- 操作日志
class OperationLog:
    """每次导入会话一条汇总 + 每条明细，永久保存，按天分片。"""

    def __init__(self, base_dir: str = LOG_DIR):
        self.base_dir = base_dir
        _ensure_dir(base_dir)

    def _day_dir(self, day: str = None):
        day = day or datetime.now().strftime("%Y%m%d")
        iso = f"{day[:4]}-{day[4:6]}-{day[6:8]}" if len(day) == 8 and day.isdigit() else day
        d = os.path.join(self.base_dir, iso)
        _ensure_dir(d)
        return d

    def _path(self, day: str = None):
        day = day or datetime.now().strftime("%Y%m%d")
        return os.path.join(self._day_dir(day), f"操作日志_{day}.csv")

    def start_session(self, session_id: str = None) -> dict:
        sid = session_id or datetime.now().strftime("%Y%m%d_%H%M%S")
        return {
            "session": sid,
            "start": datetime.now().isoformat(timespec="seconds"),
            "end": "",
            "direction": "",
            "total": 0, "success": 0, "failed": 0, "skipped": 0,
            "errors": [],
        }

    def write_session(self, sess: dict):
        """把一次会话的汇总写入日志 CSV（追加，不覆盖历史）。"""
        sess = dict(sess)
        sess["end"] = sess.get("end") or datetime.now().isoformat(timespec="seconds")
        path = self._path()
        header = ["会话", "开始", "结束", "录入类型", "总条数", "成功", "失败", "跳过", "异常原因"]
        write_header = not os.path.exists(path) or os.path.getsize(path) == 0
        try:
            with open(path, "a", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                if write_header:
                    w.writerow(header)
                w.writerow([
                    sess.get("session", ""), sess.get("start", ""), sess.get("end", ""),
                    sess.get("direction", ""), sess.get("total", 0), sess.get("success", 0),
                    sess.get("failed", 0), sess.get("skipped", 0),
                    " | ".join(str(e) for e in sess.get("errors", []))[:1000],
                ])
        except OSError:
            pass
        return path

    def write_item(self, sess_id: str, item: dict, result: str, reason: str = ""):
        """逐条明细日志：成功/失败/跳过，失败写明原因。"""
        path = os.path.join(self._day_dir(), f"明细_{datetime.now().strftime('%Y%m%d')}.csv")
        header = ["时间", "会话", "结果", "表行", "品牌", "规格", "等级", "批号", "件数", "重量", "原因"]
        write_header = not os.path.exists(path) or os.path.getsize(path) == 0
        try:
            with open(path, "a", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                if write_header:
                    w.writerow(header)
                w.writerow([
                    datetime.now().isoformat(timespec="seconds"), sess_id, result,
                    item.get("row", ""), item.get("brand", ""), item.get("spec", ""),
                    item.get("grade", ""), item.get("batch_no", ""),
                    item.get("pieces", ""), item.get("weight", ""), reason,
                ])
        except OSError:
            pass


# ---------------------------------------------------------------- 字段映射
class HeaderMapper:
    """自动识别 Excel 表头所在行与各业务字段对应的列；支持手工覆盖。"""

    def __init__(self, aliases: dict = None):
        self.aliases = aliases or FIELD_ALIASES

    def detect(self, ws, max_scan_rows: int = 12) -> dict:
        """扫描前 N 行，找出表头行并映射字段；返回 dict(header_row, map, confidence, warnings)。"""
        result = {"header_row": None, "map": {}, "confidence": 0.0, "warnings": []}
        best = None
        for r in range(1, min(max_scan_rows, ws.max_row or 0) + 1):
            cells = {}
            for c in range(1, min(ws.max_column or 0, 60) + 1):
                v = ws.cell(row=r, column=c).value
                if v is not None and str(v).strip():
                    cells[index_to_col_letter(c)] = str(v).strip()
            if not cells:
                continue
            mapped, hits = {}, 0
            for field, names in self.aliases.items():
                for letter, text in cells.items():
                    nt = norm(text)
                    if any(norm(n) and (norm(n) == nt or norm(n) in nt) for n in names):
                        mapped.setdefault(field, letter)
                        hits += 1
                        break
            score = hits / max(1, len(self.aliases))
            if best is None or score > best[0]:
                best = (score, r, mapped)
        if best and best[0] > 0:
            score, row, mapped = best
            result["header_row"] = row
            result["map"] = mapped
            result["confidence"] = round(score, 2)
            for field in REQUIRED_FIELDS:
                if field not in mapped:
                    result["warnings"].append(f"未识别关键字段「{field}」，请手工指定列")
        else:
            result["warnings"].append("未能自动识别表头，请在映射界面手工指定")
        return result

    @staticmethod
    def validate(column_map: dict) -> list:
        """校验映射完整性；返回告警列表。"""
        warns = []
        for field in REQUIRED_FIELDS:
            v = (column_map or {}).get(field)
            if not v:
                warns.append(f"缺少必填字段映射：{field}")
        return warns


# ---------------------------------------------------------------- 数据清洗
def clean_rows(rows: list) -> tuple:
    """过滤空行/无效数据：批号为空、件数与重量都为 0、纯备注行。返回 (有效行, 跳过数)。

    规则同步：件数为 0 但重量 > 0 的行（如账外批次 E-726080072C，POC 件数 0、重量 5040）
    不再被清洗拦掉，保留并标 weight_only=True，后续按 POC 允许的『0 件 + 全额重量』处理。"""
    good, skipped = [], 0
    for x in rows or []:
        batch = str(x.get("batch_no") or "").strip()
        pieces = x.get("pieces")
        try:
            p = float(pieces) if pieces not in (None, "") else 0
        except (TypeError, ValueError):
            p = 0
        try:
            w = float(x.get("weight") or 0)
        except (TypeError, ValueError):
            w = 0
        if not batch or (p <= 0 and w <= 0):
            skipped += 1
            continue
        if p <= 0 and w > 0:
            x = dict(x)
            x["weight_only"] = True
        good.append(x)
    return good, skipped


# ---------------------------------------------------------------- 断点续传
class Checkpoint:
    """按数据源+录入类型区分会话，记录已成功条目；支持异常挂起与恢复。"""

    def __init__(self, base_dir: str = CKPT_DIR):
        self.base_dir = base_dir
        _ensure_dir(base_dir)
        self.lock = threading.Lock()
        self.path = ""
        self.data = {}

    def _key(self, source: str, direction: str) -> str:
        raw = f"{source}|{direction}"
        import hashlib
        return hashlib.md5(raw.encode("utf-8")).hexdigest()[:12]

    def open(self, source: str, direction: str):
        key = self._key(source, direction)
        self.path = os.path.join(self.base_dir, f"断点_{key}.json")
        self.data = {"source": source, "direction": direction, "done": [],
                     "failed": [], "status": "running", "updated": ""}
        if os.path.exists(self.path):
            try:
                with open(self.path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if loaded.get("status") != "completed":
                    self.data.update(loaded)
            except (OSError, ValueError):
                pass
        self.save()
        return self

    @staticmethod
    def item_key(item: dict) -> str:
        return f"{item.get('row', '')}|{item.get('batch_no', '')}|{item.get('grade', '')}"

    def is_done(self, item: dict) -> bool:
        return self.item_key(item) in set(self.data.get("done", []))

    def mark_done(self, item: dict):
        with self.lock:
            k = self.item_key(item)
            if k not in self.data.setdefault("done", []):
                self.data["done"].append(k)
            self.save()

    def mark_failed(self, item: dict, reason: str):
        with self.lock:
            self.data.setdefault("failed", []).append(
                {"key": self.item_key(item), "reason": str(reason)[:300],
                 "time": datetime.now().isoformat(timespec="seconds")})
            self.save()

    def pause(self, reason: str = ""):
        with self.lock:
            self.data["status"] = "paused"
            self.data["pause_reason"] = reason[:300]
            self.data["updated"] = datetime.now().isoformat(timespec="seconds")
            self.save()

    def resume(self):
        with self.lock:
            self.data["status"] = "running"
            self.data["pause_reason"] = ""
            self.save()

    def complete(self):
        with self.lock:
            self.data["status"] = "completed"
            self.data["updated"] = datetime.now().isoformat(timespec="seconds")
            self.save()

    def save(self):
        if not self.path:
            return
        self.data["updated"] = datetime.now().isoformat(timespec="seconds")
        try:
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
            os.replace(tmp, self.path)
        except OSError:
            pass

    def summary(self) -> str:
        d = self.data
        return (f"状态={d.get('status', '')} 已完成={len(d.get('done', []))} "
                f"失败={len(d.get('failed', []))} 更新={d.get('updated', '')}")


# ---------------------------------------------------------------- 校验报告
class VerifyReport:
    """生成带明细的校验报告 CSV：每条录入结果与回读比对结论。"""

    COLUMNS = ["表行", "录入类型", "品牌", "规格", "等级", "批号", "应录件数", "应录重量",
               "POC件数", "POC重量", "结论", "差异说明", "单据号", "校验时间"]

    def __init__(self, base_dir: str = REPORT_DIR):
        self.base_dir = base_dir
        _ensure_dir(base_dir)

    def build(self, direction: str, results: list) -> str:
        """results: list[dict]，每项含 item / poc_qty / poc_weight / ok / reason / doc_no。"""
        fname = f"校验报告_{direction}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        path = os.path.join(self.base_dir, fname)
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(self.COLUMNS)
                for r in results or []:
                    it = r.get("item", {}) or {}
                    w.writerow([
                        it.get("row", ""), direction, it.get("brand", ""), it.get("spec", ""),
                        it.get("grade", ""), it.get("batch_no", ""),
                        it.get("pieces", ""), it.get("weight", ""),
                        r.get("poc_qty", ""), r.get("poc_weight", ""),
                        "一致" if r.get("ok") else "不一致",
                        r.get("reason", ""), r.get("doc_no", ""),
                        datetime.now().isoformat(timespec="seconds"),
                    ])
        except OSError:
            return ""
        return path

    @staticmethod
    def compare(item: dict, poc_row: dict, weight_tol: float = 0.02) -> tuple:
        """单条双向比对：返回 (是否一致, 差异说明)。件数精确，重量容差 2%。"""
        if not poc_row:
            return False, "POC 未回读到该批号"
        try:
            want_q = float(item.get("pieces") or 0)
            got_q = float(poc_row.get("pieces") or 0)
        except (TypeError, ValueError):
            return False, "件数解析失败"
        if abs(want_q - got_q) > 0.001:
            return False, f"件数不符：应 {want_q}，POC {got_q}"
        try:
            want_w = float(item.get("weight") or 0)
            got_w = float(poc_row.get("weight") or 0)
        except (TypeError, ValueError):
            want_w = got_w = 0
        if want_w and abs(want_w - got_w) > max(0.01, want_w * weight_tol):
            return False, f"重量不符：应 {want_w}，POC {got_w}"
        return True, ""


# ---------------------------------------------------------------- 速度档位
SPEED_PRESETS = {
    "稳健（推荐）": {"action_ms": 300, "step_ms": 180, "settle": 1.0, "desc": "每步留足余量，适合首次运行或机器较慢"},
    "快速":         {"action_ms": 180, "step_ms": 100, "settle": 0.7, "desc": "已跑顺后提速，失败自动回退"},
    "极速":         {"action_ms": 90,  "step_ms": 50,  "settle": 0.4, "desc": "熟悉流程后使用，需配合自适应节奏"},
    "保守（慢）":   {"action_ms": 600, "step_ms": 350, "settle": 1.5, "desc": "POC 偶发卡顿时使用"},
}


def speed_runtime(preset_name: str, base_runtime: dict) -> dict:
    """把速度档位套到 runtime 配置上，返回新的 runtime dict（不改原对象）。"""
    rt = dict(base_runtime or {})
    p = SPEED_PRESETS.get(preset_name) or SPEED_PRESETS["稳健（推荐）"]
    rt["action_delay_ms"] = p["action_ms"]
    rt["step_delay_ms"] = p["step_ms"]
    return rt


# ---------------------------------------------------------------- 一键编排
class OneClickRunner:
    """全流程编排器：由主程序注入各阶段回调，编排器只管顺序、状态、取消与汇总。

    用法：
        runner = OneClickRunner()
        runner.set_callbacks(read=..., entry=..., verify=..., report=...)
        result = runner.run(direction="采购入库")   # 回调返回 dict，失败可抛异常
        runner.cancel()                            # 任意时刻取消（置位，回调内检查）
    """

    STAGES = ["读取表格", "映射校验", "数据清洗", "录入 POC", "回读核对", "生成报告"]

    def __init__(self):
        self.cb = {}
        self.cancel_flag = threading.Event()
        self.progress = {"stage": "", "index": 0, "total": 0, "message": ""}
        self.result = {"ok": False, "stages": [], "summary": "", "report": "", "session": {}}

    def set_callbacks(self, **kwargs):
        self.cb.update(kwargs)

    def set_session(self, sess: dict):
        """由主程序注入会话（保证各阶段回调与汇总写入同一个会话 ID）。"""
        self.result["session"] = sess or {}

    def cancel(self):
        self.cancel_flag.set()

    def reset(self):
        self.cancel_flag.clear()
        self.result = {"ok": False, "stages": [], "summary": "", "report": ""}
        self.progress = {"stage": "", "index": 0, "total": 0, "message": ""}

    def cancelled(self) -> bool:
        return self.cancel_flag.is_set()

    def _stage(self, name: str, fn, *args, **kwargs):
        self.progress["stage"] = name
        self.progress["message"] = ""
        if self.cancelled():
            return None
        try:
            out = fn(*args, **kwargs)
            self.result["stages"].append({"stage": name, "ok": True})
            return out
        except Exception as e:
            self.result["stages"].append({"stage": name, "ok": False, "error": repr(e)})
            raise

    def run(self, direction: str = "采购入库") -> dict:
        self.reset()
        sess = self.result.get("session") or OperationLog().start_session()
        sess["direction"] = direction
        self.result["session"] = sess
        try:
            rows = self._stage("读取表格", self.cb["read"]) or []
            mapped = self._stage("映射校验", self.cb.get("map", lambda r: {"warnings": []}), rows) or {}
            for w in mapped.get("warnings", []):
                self.progress["message"] = w
            clean, skipped = self._stage("数据清洗", clean_rows, rows) or ([], 0)
            sess["total"] = len(clean)
            sess["skipped"] = skipped
            entry = self._stage("录入 POC", self.cb["entry"], clean, self) or {}
            sess["success"] = int(entry.get("success", 0))
            sess["failed"] = int(entry.get("failed", 0))
            sess["errors"] = list(entry.get("errors", []))
            verify = self._stage("回读核对", self.cb.get("verify", lambda *a: []), clean, entry, self) or []
            report = self._stage("生成报告", self.cb.get("report", lambda *a: ""), direction, verify, self) or ""
            self.result.update(ok=True, report=report, verify=verify, session=sess)
            self.result["summary"] = (
                f"一键流程完成：读取 {len(rows)} 条，清洗后 {len(clean)} 条（跳过 {skipped}），"
                f"录入成功 {sess['success']} 条，失败 {sess['failed']} 条，"
                f"校验不一致 {sum(1 for v in verify if not v.get('ok'))} 条")
        except Exception as e:
            self.result["ok"] = False
            self.result["summary"] = f"一键流程中断：{e}"
            sess.setdefault("errors", []).append(str(e))
        finally:
            OperationLog().write_session(sess)
        return self.result
