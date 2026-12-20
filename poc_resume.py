# -*- coding: utf-8 -*-
"""独立任务进度（断电/卡死续跑）+ POC 健康看门狗。

设计要点（2026-12-20 新增）：
- 点「执行补平」/「开始录入」时，先按条把任务写入 data/poc_task_progress.json（状态=待执行），
  每条含：批号、动作类型、件数、重量、仓库、日期；同时保留原始 item 供续跑还原。
- 每完成一条立刻写回「已完成 + POC 单号 + 时间」；失败写「失败 + 原因」。
- 所有写盘统一走「写临时文件 → flush+fsync → os.replace」原子替换，卡死瞬间不会写坏 JSON。
- 开单前查重：POC 已有同批号同方向单据 → 标「已完成（已存在单号）」并跳过。
- RunWatchdog：检测 POC 进程消失 / 窗口无响应 / 长时间无进展，立即抛 PocPauseError 暂停，
  不硬点；当前任务保持「待执行」，已完成状态已落盘，重启后可续跑。
"""
from __future__ import annotations

import json
import os
import threading
import time
from datetime import datetime

try:
    import poc_paths
    PROGRESS_PATH = poc_paths.cfg("poc_task_progress.json")
except Exception:
    HERE = os.path.dirname(os.path.abspath(__file__))
    PROGRESS_PATH = os.path.join(HERE, "data", "poc_task_progress.json")

ST_PENDING = "待执行"
ST_DONE = "已完成"
ST_FAILED = "失败"


def _now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def atomic_write_json(path: str, data, backup_path: str = "") -> bool:
    """先写临时文件并刷盘，再整体替换目标文件；避免卡死写坏原进度文件。"""
    try:
        d = os.path.dirname(os.path.abspath(path))
        if d:
            os.makedirs(d, exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.flush()
            try:
                os.fsync(f.fileno())
            except Exception:
                pass
        # 旧文件有效时留一份 .bak，双保险
        if backup_path and os.path.exists(path):
            try:
                import shutil
                shutil.copyfile(path, backup_path)
            except Exception:
                pass
        os.replace(tmp, path)
        return True
    except Exception:
        return False


class TaskProgress:
    """本地任务进度文件（原子写）。"""

    def __init__(self, path: str = PROGRESS_PATH):
        self.path = path
        self.bak_path = path + ".bak"
        self.data = None

    # ---------- 读写 ----------
    def load(self):
        for p in (self.path, self.bak_path):
            try:
                if os.path.exists(p):
                    with open(p, "r", encoding="utf-8") as f:
                        d = json.load(f)
                    if isinstance(d, dict) and isinstance(d.get("tasks"), list):
                        self.data = d
                        return d
            except Exception:
                continue
        self.data = None
        return None

    def save(self):
        if self.data is None:
            return False
        self.data["updated"] = _now_str()
        return atomic_write_json(self.path, self.data, backup_path=self.bak_path)

    # ---------- 创建本次任务 ----------
    @staticmethod
    def _norm_task(idx: int, raw: dict, action: str, warehouse: str, date: str) -> dict:
        it = dict(raw)
        return {
            "id": idx,
            "batch_no": str(raw.get("batch_no") or raw.get("batch") or "").strip(),
            "action": str(action or raw.get("action") or "").strip(),
            "kind": str(raw.get("_task_kind") or raw.get("kind") or "").strip(),
            "pieces": raw.get("pieces"),
            "weight": raw.get("weight"),
            "warehouse": str(warehouse or raw.get("warehouse") or "").strip(),
            "date": str(date or "").strip(),
            "grade": str(raw.get("grade") or "").strip(),
            "spec": str(raw.get("spec") or "").strip(),
            "brand": str(raw.get("brand") or "").strip(),
            "status": ST_PENDING,
            "doc_no": "",
            "time": "",
            "reason": "",
            "note": "",
            "item": it,
        }

    def create_run(self, flow: str, title: str, rows: list, action: str,
                   warehouse: str = "", date: str = "", extra: dict = None,
                   action_fn=None) -> dict:
        """新建一批独立任务并落盘。action_fn(raw)->(action, warehouse, date) 可按条定制。"""
        tasks = []
        for i, raw in enumerate(rows or []):
            a, wh, dt = action, warehouse, date
            if callable(action_fn):
                try:
                    a, wh, dt = action_fn(raw)
                except Exception:
                    pass
            t = self._norm_task(i, raw, a, wh, dt)
            tasks.append(t)
        self.data = {
            "version": 1,
            "id": "run_" + datetime.now().strftime("%Y%m%d_%H%M%S"),
            "flow": flow,
            "title": title,
            "created": _now_str(),
            "updated": _now_str(),
            "extra": dict(extra or {}),
            "tasks": tasks,
        }
        self.save()
        return self.data

    def attach_from_existing(self, data: dict):
        self.data = data
        return data

    # ---------- 查询 ----------
    def summary(self, data: dict = None) -> dict:
        d = data if data is not None else self.data
        tasks = (d or {}).get("tasks") or []
        done = sum(1 for t in tasks if t.get("status") == ST_DONE)
        failed = sum(1 for t in tasks if t.get("status") == ST_FAILED)
        pending = sum(1 for t in tasks if t.get("status") == ST_PENDING)
        return {"total": len(tasks), "done": done, "failed": failed,
                "pending": pending, "unfinished": len(tasks) - done}

    def active(self):
        """返回未完成的进度（含待执行或失败）；全部已完成返回 None。"""
        d = self.load()
        if not d:
            return None
        if self.summary(d)["unfinished"] <= 0:
            return None
        return d

    def tasks_by_ids(self, ids) -> list:
        ids = list(ids or [])
        idx = {t.get("id"): t for t in (self.data or {}).get("tasks", [])}
        out = []
        for i in ids:
            t = idx.get(i)
            if t is not None:
                t["item"] = dict(t.get("item") or {})
                t["item"]["_task_id"] = t["id"]
                out.append(t)
        return out

    def select_ids(self, data: dict, mode: str) -> list:
        """mode: resume=待执行+失败；failed=只失败；restart=全部重置为待执行。"""
        tasks = (data or {}).get("tasks") or []
        if mode == "restart":
            for t in tasks:
                t.update({"status": ST_PENDING, "doc_no": "", "time": "",
                          "reason": "", "note": ""})
            self.data = data
            self.save()
            return [t["id"] for t in tasks]
        if mode == "failed":
            return [t["id"] for t in tasks if t.get("status") == ST_FAILED]
        # 断点继续：待执行 + 失败（已完成跳过）
        return [t["id"] for t in tasks if t.get("status") != ST_DONE]

    # ---------- 状态更新（每次立即落盘） ----------
    def _task(self, task_id):
        for t in (self.data or {}).get("tasks", []):
            if t.get("id") == task_id:
                return t
        return None

    def mark_done(self, task_id, doc_no: str = "", note: str = ""):
        t = self._task(task_id)
        if t is None:
            return
        t.update({"status": ST_DONE, "doc_no": str(doc_no or ""),
                  "time": _now_str(), "reason": "", "note": note})
        self.save()

    def mark_existing(self, task_id, doc_no: str = ""):
        self.mark_done(task_id, doc_no=doc_no, note="已完成（已存在单号）")

    def mark_failed(self, task_id, reason: str):
        t = self._task(task_id)
        if t is None:
            return
        t.update({"status": ST_FAILED, "reason": str(reason or ""), "time": _now_str()})
        self.save()

    def mark_pending(self, task_id, note: str = ""):
        t = self._task(task_id)
        if t is None:
            return
        t.update({"status": ST_PENDING, "note": note})
        self.save()

    def reset_all(self):
        self.save()


# ---------------------------------------------------------------- 看门狗
class PocPauseError(RuntimeError):
    """POC 无响应/进程消失/长时间不刷新 → 暂停任务（不硬点，保留进度续跑）。"""

    def __init__(self, reason: str, done: int = 0, total: int = 0):
        super().__init__(reason)
        self.reason = reason
        self.done = done
        self.total = total


class RunWatchdog:
    """POC 健康监控：进程消失 / 窗口 Hung / 心跳超时 → 置暂停原因。"""

    def __init__(self, hwnd_getter, timeout_sec: float = 120.0, log=None):
        self.hwnd_getter = hwnd_getter
        self.timeout_sec = max(10.0, float(timeout_sec or 120.0))
        self.log = log or (lambda *_a, **_k: None)
        self.last_heartbeat = time.time()
        self.reason = ""
        self._stop = threading.Event()
        self._thread = None

    def touch(self, *_a, **_k):
        self.last_heartbeat = time.time()

    def start(self):
        self.touch()
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()
        return self

    def stop(self):
        self._stop.set()
        try:
            if self._thread is not None:
                self._thread.join(timeout=1.0)
        except Exception:
            pass

    def _loop(self):
        while not self._stop.wait(1.2):
            try:
                r = self._probe()
                if r and not self.reason:
                    self.reason = r
                    try:
                        self.log(f"[POC看门狗] 检测到异常：{r}，立即暂停，不再点击")
                    except Exception:
                        pass
            except Exception:
                pass

    @staticmethod
    def _hwnd_alive(hwnd) -> bool:
        try:
            import win32gui
            return bool(hwnd) and bool(win32gui.IsWindow(hwnd))
        except Exception:
            return bool(hwnd)

    def _probe(self) -> str:
        try:
            hwnd = int(self.hwnd_getter() or 0)
        except Exception:
            hwnd = 0
        if not hwnd or not self._hwnd_alive(hwnd):
            return "POC 进程/窗口已消失"
        try:
            import ctypes
            user32 = ctypes.windll.user32
            if user32.IsHungAppWindow(hwnd):
                return "POC 无响应（窗口未响应）"
            res = ctypes.c_size_t(0)
            SMTO_ABORTIFHUNG = 0x0002
            ok = user32.SendMessageTimeoutW(hwnd, 0, 0, 0, SMTO_ABORTIFHUNG, 800,
                                            ctypes.byref(res))
            if not ok:
                return "POC 无响应（消息超时）"
        except Exception:
            pass
        if time.time() - self.last_heartbeat > self.timeout_sec:
            return f"POC 超过 {int(self.timeout_sec)} 秒无进展/无刷新"
        return ""

    def ensure_ok(self, done: int = 0, total: int = 0):
        """任一步骤前调用：有暂停原因立即抛 PocPauseError（不硬点）。"""
        if not self.reason:
            try:
                r = self._probe()
                if r:
                    self.reason = r
            except Exception:
                pass
        if self.reason:
            raise PocPauseError(self.reason, done=done, total=total)
        self.touch()