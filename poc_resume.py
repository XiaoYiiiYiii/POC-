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
import re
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

# ---- 看门狗默认参数（均可在助手设置里调整；默认放宽，避免单次短超时误判）----
WD_DEFAULT_MSG_TIMEOUT_MS = 5000      # 单次窗口消息探测超时（毫秒）
WD_DEFAULT_BUSY_WAIT_SEC = 45.0       # 判定忙碌/加载慢后最多等待恢复的秒数
WD_DEFAULT_PROBE_INTERVAL_SEC = 2.0   # 忙碌期间每隔多少秒探测一次
WD_DEFAULT_CONFIRM_COUNT = 3          # 消息超时后连续探测多少次才进入忙碌等待
WD_DEFAULT_RECOVER_RETRIES = 2        # 真异常暂停前重新激活/重连接口的恢复尝试次数
WD_DEFAULT_AUTO_DISMISS_POPUP = True  # 检测到模态弹窗是否自动点『确定/是/关闭』


def watchdog_config(cfg: dict = None) -> dict:
    """从助手配置里读出看门狗参数（缺省/非法值回退默认值）。"""
    w = dict((cfg or {}).get("watchdog") or {})
    def _num(key, default, lo, hi, cast=float):
        try:
            v = cast(w.get(key))
        except Exception:
            v = default
        if v < lo:
            v = lo
        if v > hi:
            v = hi
        return v
    return {
        "msg_timeout_ms": int(_num("msg_timeout_ms", WD_DEFAULT_MSG_TIMEOUT_MS, 500, 60000, int)),
        "busy_wait_sec": float(_num("busy_wait_sec", WD_DEFAULT_BUSY_WAIT_SEC, 5, 300)),
        "probe_interval_sec": float(_num("probe_interval_sec", WD_DEFAULT_PROBE_INTERVAL_SEC, 0.2, 10)),
        "confirm_count": int(_num("confirm_count", WD_DEFAULT_CONFIRM_COUNT, 1, 10, int)),
        "recover_retries": int(_num("recover_retries", WD_DEFAULT_RECOVER_RETRIES, 0, 5, int)),
        "auto_dismiss_popup": bool(w.get("auto_dismiss_popup", WD_DEFAULT_AUTO_DISMISS_POPUP)),
    }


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
            "stage": "待执行",          # 当前阶段：待执行 / 已录入待保存 / 已复核 / 已保存 / 已完成 / 失败
            "entered": False,            # 明细已成功录入并逐格回读确认（尚未保存整单）
            "entered_time": "",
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
        # 已录入待保存：明细已进 POC 单据并逐格回读通过（整单未保存），仍保持待执行状态、续跑会重新录入
        entered = sum(1 for t in tasks if t.get("status") != ST_DONE and t.get("entered")
                      and t.get("status") != ST_FAILED)
        processed = done + entered       # 日志/弹窗里的“已完成 X 条”= 已保存单据 + 已录入待保存
        next_batch = ""
        for t in tasks:
            if t.get("status") != ST_DONE and t.get("status") != ST_FAILED and not t.get("entered"):
                next_batch = str(t.get("batch_no") or "")
                break
        if not next_batch:
            for t in tasks:
                if t.get("status") != ST_DONE:
                    next_batch = str(t.get("batch_no") or "")
                    break
        cur = (d or {}).get("current") or {}
        return {"total": len(tasks), "done": done, "entered": entered, "processed": processed,
                "failed": failed, "pending": pending, "unfinished": len(tasks) - done,
                "next_batch": next_batch, "current_step": str(cur.get("step") or ""),
                "current_batch": str(cur.get("batch_no") or "")}

    def _sync_counters(self):
        """把汇总计数写入 data.counters（每次落盘都同步，断点文件里直接可读）。"""
        if not isinstance(self.data, dict):
            return
        sm = self.summary(self.data)
        self.data["counters"] = {k: sm[k] for k in ("total", "done", "entered", "processed",
                                                    "failed", "pending", "next_batch")}

    def save(self):
        if self.data is None:
            return False
        self._sync_counters()
        self.data["updated"] = _now_str()
        return atomic_write_json(self.path, self.data, backup_path=self.bak_path)

    def set_step(self, step: str, batch_no: str = "", doc_no: str = ""):
        """记录当前进行到第几步并立即原子落盘（步骤文案 + 当前批号）。"""
        if not isinstance(self.data, dict):
            return
        cur = dict(self.data.get("current") or {})
        cur.update({"step": str(step or ""), "time": _now_str()})
        if batch_no:
            cur["batch_no"] = str(batch_no)
        if doc_no:
            cur["doc_no"] = str(doc_no)
        cur.pop("pause_reason", None)
        self.data["current"] = cur
        self.save()

    def mark_paused(self, reason: str):
        if not isinstance(self.data, dict):
            return
        cur = dict(self.data.get("current") or {})
        cur["pause_reason"] = str(reason or "")
        cur["paused_time"] = _now_str()
        self.data["current"] = cur
        self.data["last_pause"] = {"reason": str(reason or ""), "time": _now_str(),
                                   "step": cur.get("step", ""), "batch_no": cur.get("batch_no", "")}
        self.save()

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
                          "reason": "", "note": "", "stage": "待执行",
                          "entered": False, "entered_time": ""})
            self.data = data
            self.save()
            return [t["id"] for t in tasks]
        if mode == "failed":
            selected = [t["id"] for t in tasks if t.get("status") == ST_FAILED]
        else:
            # 断点继续：待执行 + 失败（已完成跳过）
            selected = [t["id"] for t in tasks if t.get("status") != ST_DONE]
        # 被重新纳入本次执行的历史失败项先复位为『待执行』，避免重跑过程中“失败数+已录入数”重复计数
        changed = False
        for t in tasks:
            if t.get("id") in selected and t.get("status") == ST_FAILED:
                t.update({"status": ST_PENDING, "reason": "", "entered": False,
                          "entered_time": "", "stage": "待执行", "time": ""})
                changed = True
        if changed:
            self.data = data
            self.save()
        return selected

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
        t.update({"status": ST_DONE, "stage": "已完成（已保存/已有单）", "entered": True,
                  "entered_time": t.get("entered_time") or _now_str(),
                  "doc_no": str(doc_no or ""), "time": _now_str(), "reason": "", "note": note})
        self.save()

    def mark_entered(self, task_id, step: str = "已录入待保存", note: str = "", doc_no: str = ""):
        """某条明细成功录入并逐格回读通过后立即调用：记 entered + 阶段 + 时间，原子落盘。"""
        t = self._task(task_id)
        if t is None:
            return
        t.update({"entered": True, "entered_time": _now_str(),
                  "stage": str(step or "已录入待保存"), "note": note or t.get("note", "")})
        if doc_no:
            t["doc_no"] = str(doc_no)
        self.save()

    def mark_stage(self, task_id, stage: str, note: str = "", doc_no: str = ""):
        t = self._task(task_id)
        if t is None:
            return
        t["stage"] = str(stage or "")
        if note:
            t["note"] = str(note)
        if doc_no:
            t["doc_no"] = str(doc_no)
        self.save()

    def clear_entered(self, task_ids=None):
        """重新开单/续跑前清掉『已录入待保存』标记（未保存草稿里的明细需重新录入）。"""
        ids = set(task_ids) if task_ids is not None else None
        for t in (self.data or {}).get("tasks") or []:
            if t.get("status") == ST_DONE:
                continue
            if ids is not None and t.get("id") not in ids:
                continue
            if t.get("entered"):
                t.update({"entered": False, "entered_time": "", "stage": "待执行"})
        self.save()

    def mark_existing(self, task_id, doc_no: str = ""):
        self.mark_done(task_id, doc_no=doc_no, note="已完成（已存在单号）")

    def mark_failed(self, task_id, reason: str):
        t = self._task(task_id)
        if t is None:
            return
        t.update({"status": ST_FAILED, "stage": "失败", "entered": False,
                  "reason": str(reason or ""), "time": _now_str()})
        self.save()

    def mark_pending(self, task_id, note: str = ""):
        t = self._task(task_id)
        if t is None:
            return
        t.update({"status": ST_PENDING, "stage": "待执行", "entered": False,
                  "entered_time": "", "note": note})
        self.save()

    def reset_all(self):
        self.save()

    def progress_line(self, data: dict = None) -> str:
        """统一的进度文案：已完成 X 条 / 共 N 条（已保存单据 a，已录入待保存 b，失败 c）；下一条批号：…"""
        sm = self.summary(data)
        return (f"已完成 {sm['processed']} 条 / 共 {sm['total']} 条"
                f"（已保存单据 {sm['done']} 条，已录入待保存 {sm['entered']} 条，失败 {sm['failed']} 条）；"
                f"下一条批号：{sm.get('next_batch') or '—'}")


# ---------------------------------------------------------------- 看门狗（分级探测 + 忙碌自动恢复）
class PocPauseError(RuntimeError):
    """POC 真异常（进程消失/窗口句柄失效/持续超过最大等待仍无响应）→ 暂停任务（不硬点，保留进度续跑）。"""

    def __init__(self, reason: str, done: int = 0, total: int = 0):
        super().__init__(reason)
        self.reason = reason
        self.done = done
        self.total = total


_POPUP_POS = ("确定", "是", "知道了", "好的", "继续", "重试", "关闭")
_POPUP_NEG = ("取消", "否")


def _norm_btn(s: str) -> str:
    s = str(s or "").replace("&", "")
    s = re.sub(r"[\(（].*?[\)）]", "", s)
    s = re.sub(r"\s+", "", s)
    return s


def _poc_process_alive(hwnd):
    """① 检查 POC 进程是否还在、窗口句柄是否有效。返回 (alive, reason)。"""
    try:
        import ctypes
        import win32gui
        import win32process
        h = int(hwnd or 0)
        if not h or not win32gui.IsWindow(h):
            return False, "POC 窗口句柄失效/窗口已关闭"
        _, pid = win32process.GetWindowThreadProcessId(h)
        if not pid:
            return False, "POC 进程不存在（窗口无所属进程）"
        k32 = ctypes.windll.kernel32
        k32.OpenProcess.restype = ctypes.c_void_p
        k32.OpenProcess.argtypes = [ctypes.c_uint, ctypes.c_int, ctypes.c_uint]
        k32.CloseHandle.argtypes = [ctypes.c_void_p]
        k32.GetExitCodeProcess.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_ulong)]
        hp = k32.OpenProcess(0x1000, False, int(pid))  # PROCESS_QUERY_LIMITED_INFORMATION
        if not hp:
            return False, f"POC 进程已退出/无法访问（PID={pid}）"
        try:
            code = ctypes.c_ulong(0)
            if k32.GetExitCodeProcess(hp, ctypes.byref(code)) and code.value != 259:  # STILL_ACTIVE
                return False, f"POC 进程已退出（PID={pid}，退出码={code.value}）"
        finally:
            k32.CloseHandle(hp)
        return True, ""
    except Exception as e:
        return False, f"POC 进程/窗口探测失败：{type(e).__name__}: {e}"


def _send_message_timeout(hwnd, timeout_ms=WD_DEFAULT_MSG_TIMEOUT_MS) -> bool:
    """③ 窗口响应探测：向主窗发 WM_NULL，短超时内返回即视为可响应。"""
    try:
        import ctypes
        user32 = ctypes.windll.user32
        res = ctypes.c_size_t(0)
        SMTO_ABORTIFHUNG = 0x0002
        ok = user32.SendMessageTimeoutW(int(hwnd), 0, 0, 0, SMTO_ABORTIFHUNG,
                                        int(timeout_ms), ctypes.byref(res))
        return bool(ok)
    except Exception:
        return True


def _uia_window_texts_buttons(win_hwnd):
    """读取一个弹窗的按钮与文字（UIA 控件树）。返回 (buttons[(name,ctrl)], texts[str], map)。"""
    import uiautomation as auto
    root = auto.ControlFromHandle(int(win_hwnd))
    buttons, texts = [], []

    def walk(ctrl, depth=0):
        if depth > 7:
            return
        try:
            ct = ctrl.ControlTypeName
            nm = str(ctrl.Name or "").strip()
            if ct in ("ButtonControl", "SplitButtonControl") and nm:
                buttons.append((nm, ctrl))
            elif ct in ("TextControl", "DocumentControl", "EditControl", "WindowControl",
                        "TitleBarControl", "PaneControl") and nm:
                if nm not in texts and len(nm) <= 300:
                    texts.append(nm)
            for ch in ctrl.GetChildren():
                walk(ch, depth + 1)
        except Exception:
            pass

    walk(root)
    return buttons, texts


def _ocr_rect_text(rect):
    try:
        from PIL import ImageGrab
        import poc_docgrid
        im = ImageGrab.grab(bbox=tuple(int(v) for v in rect))
        if im is None:
            return ""
        items = poc_docgrid.ocr_image(im)
        return " ".join(str(t).strip() for t, _b, _s in (items or []) if str(t).strip())
    except Exception:
        return ""


def _click_popup_button(win_hwnd, ctrl, rect):
    """优先 UIA Invoke；失败则把弹窗置前点按钮中心。"""
    try:
        pat = ctrl.GetInvokePattern()
        if pat is not None:
            pat.Invoke()
            return True
    except Exception:
        pass
    try:
        r = ctrl.BoundingRectangle
        x = int((r.left + r.right) // 2)
        y = int((r.top + r.bottom) // 2)
        if x > 0 and y > 0:
            try:
                import win32gui
                win32gui.SetForegroundWindow(int(win_hwnd))
            except Exception:
                pass
            time.sleep(0.15)
            import pyautogui
            pyautogui.click(x, y)
            return True
    except Exception:
        pass
    return False


def probe_poc_popups(main_hwnd, allow_click: bool = True, log=None, ocr_fn=None) -> dict:
    """② 检测挡住主窗的 POC 模态弹窗（保存确认、错误提示、审核警告等）：
    枚举同进程的可见顶层窗 → 读 UIA 按钮/文字（文本不足时 OCR 截图兜底）→ 按配置自动点『确定/是/关闭』。
    返回 {"found","hwnd","title","text","button","handled","buttons"}；未发现返回 found=False。"""
    out = {"found": False, "hwnd": 0, "title": "", "text": "", "button": "", "handled": False, "buttons": []}
    try:
        import win32gui
        import win32process
        main = int(main_hwnd or 0)
        if not main or not win32gui.IsWindow(main):
            return out
        _, pid = win32process.GetWindowThreadProcessId(main)
        main_disabled = not bool(win32gui.IsWindowEnabled(main))
        cands = []

        def cb(h, _):
            try:
                if h == main or not win32gui.IsWindowVisible(h) or win32gui.IsIconic(h):
                    return
                _, p = win32process.GetWindowThreadProcessId(h)
                if p != pid or win32gui.GetParent(h):
                    return
                l, t, r, b = win32gui.GetWindowRect(h)
                if r - l < 120 or b - t < 60:
                    return
                cands.append((h, win32gui.GetClassName(h) or "", win32gui.GetWindowText(h) or "", (l, t, r, b)))
            except Exception:
                pass

        win32gui.EnumWindows(cb, None)
        for h, cls, title, rect in cands:
            try:
                btns, texts = _uia_window_texts_buttons(h)
            except Exception:
                btns, texts = [], []
            norm_btns = [(_norm_btn(n), n, c) for n, c in btns]
            core_pos = [x for x in norm_btns if x[0] in ("确定", "是", "知道了", "好的", "继续", "重试")]
            is_dialog = (main_disabled or cls == "#32770"
                         or (core_pos and len(btns) <= 8))
            if not is_dialog:
                continue
            btn_names = {n for n, _ in btns}
            parts = []
            for x in texts:
                if x and x not in btn_names and x != title and x not in parts:
                    parts.append(x)
            txt = "；".join(parts)
            if len(txt.strip()) < 4:
                try:
                    ocr_txt = (ocr_fn or _ocr_rect_text)(rect) or ""
                except Exception:
                    ocr_txt = ""
                if ocr_txt and ocr_txt not in txt:
                    txt = (txt + "；" + ocr_txt).strip("；")
            chosen = None
            for pref in _POPUP_POS:
                for nb, raw, ctrl in norm_btns:
                    if nb == pref:
                        chosen = (raw, ctrl)
                        break
                if chosen:
                    break
            out.update({"found": True, "hwnd": h, "title": title, "text": txt,
                        "button": chosen[0] if chosen else "",
                        "buttons": [raw for _, raw in btns], "handled": False})
            if allow_click and chosen:
                out["handled"] = bool(_click_popup_button(h, chosen[1], rect))
            return out
    except Exception:
        pass
    return out


def probe_poc_before_resume(main_hwnd, log=None, cfg: dict = None, retries: int = 3) -> dict:
    """断点续跑前探测：进程/窗口是否正常、是否被残留弹窗挡住（自动处理）、最终是否响应。
    返回 {"ok": bool, "reason": str, "popup": dict|None}。"""
    log = log or (lambda *_a, **_k: None)
    wc = watchdog_config(cfg)
    alive, why = _poc_process_alive(main_hwnd)
    if not alive:
        return {"ok": False, "reason": why, "popup": None}
    last_popup = None
    for attempt in range(max(1, int(retries or 1))):
        if _send_message_timeout(main_hwnd, wc["msg_timeout_ms"]):
            return {"ok": True, "reason": "", "popup": last_popup}
        pop = probe_poc_popups(main_hwnd, allow_click=wc["auto_dismiss_popup"], log=log)
        if pop.get("found"):
            last_popup = pop
            preview = (pop.get("text") or pop.get("title") or "")[:160]
            if pop.get("handled"):
                log(f"[断点续跑] 续跑前发现残留弹窗：{preview} → 自动点击『{pop.get('button')}』")
            else:
                log(f"[断点续跑] 续跑前发现残留弹窗：{preview}（未能自动处理，按钮={pop.get('buttons')}）")
        time.sleep(0.8)
    alive, why = _poc_process_alive(main_hwnd)
    if not alive:
        return {"ok": False, "reason": why, "popup": last_popup}
    if _send_message_timeout(main_hwnd, wc["msg_timeout_ms"]):
        return {"ok": True, "reason": "", "popup": last_popup}
    return {"ok": False, "reason": "POC 仍无响应/忙碌（已尝试重新激活并处理残留弹窗）", "popup": last_popup}


class RunWatchdog:
    """POC 健康监控（分级探测 + 忙碌自动恢复）：
    ① 进程/窗口句柄有效性；
    ② 截图/控件识别模态弹窗（保存确认/错误提示/审核警告），按配置自动点确定或关闭；
    ③ SendMessageTimeout 短超时连续探测多次：仅当持续超过 busy_wait_sec 仍无响应才判真异常；
    忙碌/加载慢期间进入等待恢复（不点击，状态回调显示“POC 忙碌中，已等待 X 秒”），恢复后主流程自动从当前步骤继续。
    真异常暂停前先尝试重新激活窗口、请求主线程重连接口 recover_retries 次。"""

    def __init__(self, hwnd_getter, timeout_sec: float = 180.0, log=None,
                 msg_timeout_ms: int = WD_DEFAULT_MSG_TIMEOUT_MS,
                 busy_wait_sec: float = WD_DEFAULT_BUSY_WAIT_SEC,
                 probe_interval_sec: float = WD_DEFAULT_PROBE_INTERVAL_SEC,
                 confirm_count: int = WD_DEFAULT_CONFIRM_COUNT,
                 recover_retries: int = WD_DEFAULT_RECOVER_RETRIES,
                 auto_dismiss_popup: bool = WD_DEFAULT_AUTO_DISMISS_POPUP,
                 status_cb=None, recover_cb=None, popup_probe=None):
        self.hwnd_getter = hwnd_getter
        self.timeout_sec = max(10.0, float(timeout_sec or 180.0))
        self.msg_timeout_ms = max(500, int(msg_timeout_ms or WD_DEFAULT_MSG_TIMEOUT_MS))
        self.busy_wait_sec = max(1.0, float(busy_wait_sec or WD_DEFAULT_BUSY_WAIT_SEC))
        self.probe_interval_sec = max(0.2, float(probe_interval_sec or WD_DEFAULT_PROBE_INTERVAL_SEC))
        self.confirm_count = max(1, int(confirm_count or WD_DEFAULT_CONFIRM_COUNT))
        self.recover_retries = max(0, int(recover_retries if recover_retries is not None else WD_DEFAULT_RECOVER_RETRIES))
        self.auto_dismiss_popup = bool(auto_dismiss_popup)
        self.status_cb = status_cb
        self.recover_cb = recover_cb
        self.popup_probe = popup_probe or probe_poc_popups
        self.log = log or (lambda *_a, **_k: None)
        self.last_heartbeat = time.time()
        self.reason = ""
        self.state = "ok"                # ok / busy / dead
        self.busy_since = 0.0
        self.busy_elapsed = 0.0
        self.busy_log_sec = -1
        self.last_popup = {}
        self.need_reconnect = False
        self.last_recovery = {}
        self._last_popup_sig = None
        self._last_status = ""
        self._stop = threading.Event()
        self._thread = None
        # 免打扰窗口：写明细/写表头/保存/审核等长动作期间暂停判定（仍检查进程存活）
        self._quiet_lock = threading.Lock()
        self._quiet_depth = 0
        self._quiet_label = ""
        self._quiet_since = 0.0
        # 暂停/急停期间冻结「无进展」计时：冻结时只做进程/句柄存活检查，不累计忙碌等待
        self._clock_frozen = False

    def freeze_clock(self):
        """暂停/急停期间冻结忙碌计时：不累计 busy_wait，恢复后重新计时。"""
        self._clock_frozen = True
        self.busy_since = 0.0
        self.busy_elapsed = 0.0
        if self.state == "busy":
            self.state = "ok"
            self._emit_status("")
        self._say("[POC看门狗] 暂停/急停期间冻结无进展计时")

    def unfreeze_clock(self):
        """恢复执行：重置忙碌计时，从头累计。"""
        self._clock_frozen = False
        self.busy_since = 0.0
        self.busy_elapsed = 0.0
        self.touch()
        self._say("[POC看门狗] 恢复执行，重新计时")

    def touch(self, *_a, **_k):
        # 兼容旧接口：仅记录时间，不再作为存活判据（存活只看进程/句柄/窗口消息）
        self.last_heartbeat = time.time()

    @property
    def in_quiet(self) -> bool:
        with self._quiet_lock:
            return self._quiet_depth > 0

    def enter_quiet(self, label: str = ""):
        """进入免打扰窗口：暂停消息探测/忙碌判定/自动恢复，仅保留进程与句柄存活检查。"""
        with self._quiet_lock:
            self._quiet_depth += 1
            if self._quiet_depth == 1:
                self._quiet_label = str(label or "")
                self._quiet_since = time.time()
                self._say(f"[POC看门狗] 进入免打扰窗口（{self._quiet_label or '长动作'}），暂停无响应判定")
            if self.state == "busy":
                self.state = "ok"
                self.busy_since = 0.0
                self.busy_elapsed = 0.0
                self._emit_status("")

    def exit_quiet(self):
        """退出免打扰窗口：重置忙碌计时，恢复常规存活探测。"""
        with self._quiet_lock:
            if self._quiet_depth > 0:
                self._quiet_depth -= 1
            if self._quiet_depth == 0:
                label = self._quiet_label
                elapsed = time.time() - self._quiet_since if self._quiet_since else 0.0
                self._quiet_label = ""
                self.busy_since = 0.0
                self.busy_elapsed = 0.0
                if self.state == "busy":
                    self.state = "ok"
                    self._emit_status("")
                if label:
                    try:
                        self.log(f"[POC看门狗] 退出免打扰窗口（{label}，历时 {elapsed:.1f}s），恢复存活探测")
                    except Exception:
                        pass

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

    def _say(self, msg: str):
        try:
            self.log(msg)
        except Exception:
            pass

    def _emit_status(self, text: str):
        if text == self._last_status:
            return
        self._last_status = text
        cb = self.status_cb
        if cb is not None:
            try:
                cb(text)
            except Exception:
                pass

    def _hwnd(self) -> int:
        try:
            return int(self.hwnd_getter() or 0)
        except Exception:
            return 0

    def _loop(self):
        while not self._stop.wait(0.4):
            try:
                self._tick()
            except Exception as e:
                self._say(f"[POC看门狗] 探测异常（继续监控）: {type(e).__name__}: {e}")

    def _check_popup(self, hwnd):
        try:
            pop = self.popup_probe(hwnd, allow_click=self.auto_dismiss_popup, log=self.log)
        except Exception as e:
            return None
        if not pop or not pop.get("found"):
            return None
        sig = (pop.get("hwnd"), pop.get("text"), pop.get("button"), pop.get("handled"))
        if sig != self._last_popup_sig:
            self._last_popup_sig = sig
            self.last_popup = dict(pop)
            self.last_popup["time"] = _now_str()
            preview = (pop.get("text") or pop.get("title") or "")[:200]
            if pop.get("handled"):
                self._say(f"[POC看门狗] 检测到 POC 弹窗（疑似‘无响应’实为模态对话框）：{preview} → 按配置自动点击『{pop.get('button')}』")
            else:
                self._say(f"[POC看门狗] 检测到 POC 弹窗：{preview}（未自动点击，按钮={pop.get('buttons')}）")
        return pop

    def _tick(self):
        if self.reason:
            return
        if self._clock_frozen:
            # 暂停/急停期间：只保留进程/句柄存活检查，不探测消息、不累计忙碌等待
            hwnd = self._hwnd()
            alive, why = _poc_process_alive(hwnd)
            if not alive:
                self._finalize(why)
            return
        hwnd = self._hwnd()
        alive, why = _poc_process_alive(hwnd)
        if not alive:
            self._finalize(why)
            return
        # 存活判据只有：进程存活 + 窗口句柄有效 + 窗口消息有响应（WM_NULL 短超时）。
        # 不再用“界面是否刷新/心跳是否上报”判定异常——界面重绘、录入盲等都会误杀。
        if self.in_quiet:
            # 写明细/写表头/保存/审核等长动作期间：只保留上面的进程/句柄检查，不做消息探测与弹窗点击
            return
        responsive = _send_message_timeout(hwnd, self.msg_timeout_ms)
        if responsive:
            if self.state == "busy":
                elapsed = time.time() - self.busy_since
                self.state = "ok"
                self.busy_elapsed = elapsed
                self.last_recovery = {"mode": "busy_wait", "elapsed": elapsed, "time": _now_str()}
                self._say(f"[POC看门狗] POC 已恢复响应（忙碌等待 {elapsed:.1f} 秒），自动从当前步骤继续，不暂停、不丢单")
                self._emit_status("")
            self._last_popup_sig = None
            return
        # 消息超时：先看是否被模态弹窗挡住（保存确认/错误提示/审核警告）
        pop = self._check_popup(hwnd)
        if pop and pop.get("handled"):
            time.sleep(0.5)
            if _send_message_timeout(hwnd, self.msg_timeout_ms):
                if self.state == "busy":
                    elapsed = time.time() - self.busy_since
                    self.state = "ok"
                    self.busy_elapsed = elapsed
                    self.last_recovery = {"mode": "popup_dismiss", "elapsed": elapsed, "time": _now_str()}
                    self._say(f"[POC看门狗] 弹窗已处理，POC 恢复响应（忙碌等待 {elapsed:.1f} 秒），自动继续当前步骤")
                    self._emit_status("")
                else:
                    self._say("[POC看门狗] 弹窗已处理，POC 响应正常")
                self._last_popup_sig = None
                return
        if self.state != "busy":
            # 短超时连续探测多次，排除单次抖动
            for _k in range(self.confirm_count - 1):
                if self._stop.wait(0.35):
                    return
                alive, why = _poc_process_alive(hwnd)
                if not alive:
                    self._finalize(why)
                    return
                if _send_message_timeout(hwnd, self.msg_timeout_ms):
                    return
                p2 = self._check_popup(hwnd)
                if p2 and p2.get("handled"):
                    time.sleep(0.5)
                    if _send_message_timeout(hwnd, self.msg_timeout_ms):
                        return
            self.state = "busy"
            self.busy_since = time.time()
            self.busy_log_sec = -1
            self._say(f"[POC看门狗] POC 消息超时（连续 {self.confirm_count} 次探测无响应），暂不判定死机："
                      f"按忙碌/加载慢处理，进入等待恢复（每 {self.probe_interval_sec:g} 秒探测一次，"
                      f"最多等待 {self.busy_wait_sec:g} 秒，期间不点击）")
        # busy：轮询等待
        elapsed = time.time() - self.busy_since
        self.busy_elapsed = elapsed
        sec = int(elapsed)
        self._emit_status(f"POC 忙碌中，已等待 {sec} 秒（最多 {int(self.busy_wait_sec)} 秒，期间不点击）")
        if sec >= 5 and sec // 5 != self.busy_log_sec:
            self.busy_log_sec = sec // 5
            self._say(f"[POC看门狗] POC 忙碌中，已等待 {sec} 秒（最多 {int(self.busy_wait_sec)} 秒；期间不点击，等待自动恢复）")
        if elapsed >= self.busy_wait_sec:
            self._finalize_after_recovery(hwnd, elapsed)

    def _finalize_after_recovery(self, hwnd, elapsed):
        """持续超过最大等待时间：暂停前尝试重新激活窗口、重连接口、重试探测 2~3 次。"""
        if self.in_quiet:
            return
        for attempt in range(1, self.recover_retries + 1):
            if self._stop.is_set() or self.reason or self.in_quiet:
                return
            self._say(f"[POC看门狗] 持续无响应 {elapsed:.0f} 秒，暂停前恢复尝试 {attempt}/{self.recover_retries}："
                      "重新激活 POC 窗口并重连接口…")
            self.need_reconnect = True
            try:
                if self.recover_cb is not None:
                    self.recover_cb(hwnd, attempt)
            except Exception as e:
                self._say(f"[POC看门狗] 恢复尝试 {attempt} 异常：{type(e).__name__}: {e}")
            for _k in range(max(1, self.confirm_count)):
                if self._stop.wait(min(1.0, max(0.2, self.probe_interval_sec / 2))):
                    return
                alive, why = _poc_process_alive(hwnd)
                if not alive:
                    self._finalize(why)
                    return
                if _send_message_timeout(hwnd, self.msg_timeout_ms):
                    el2 = time.time() - self.busy_since
                    self.state = "ok"
                    self.busy_elapsed = el2
                    self.last_recovery = {"mode": "reactivate", "attempt": attempt, "elapsed": el2, "time": _now_str()}
                    self._say(f"[POC看门狗] 第 {attempt} 次重新激活/重连后 POC 恢复响应（累计等待 {el2:.1f} 秒），"
                              "自动从当前步骤继续，不暂停、不丢单")
                    self._emit_status("")
                    return
                p2 = self._check_popup(hwnd)
                if p2 and p2.get("handled"):
                    time.sleep(0.5)
                    if _send_message_timeout(hwnd, self.msg_timeout_ms):
                        el2 = time.time() - self.busy_since
                        self.state = "ok"
                        self.last_recovery = {"mode": "popup_after_reactivate", "attempt": attempt, "elapsed": el2, "time": _now_str()}
                        self._say(f"[POC看门狗] 弹窗处理后 POC 恢复响应（累计等待 {el2:.1f} 秒），自动继续当前步骤")
                        self._emit_status("")
                        return
        if self.in_quiet:
            return
        self._finalize(f"POC 无响应（消息超时持续 {elapsed:.0f} 秒，超过最大等待 {self.busy_wait_sec:g} 秒；"
                       f"已重新激活窗口并重连接口 {self.recover_retries} 次仍无响应）")

    def _finalize(self, reason: str):
        if self.reason:
            return
        self.state = "dead"
        self.reason = str(reason or "POC 异常")
        self._say(f"[POC看门狗] 判定真异常：{self.reason}；已暂停，不再点击（断点进度已保存）")
        self._emit_status("")

    # 兼容旧调用：立即探测并返回暂停原因（真异常才返回非空）
    def _probe(self) -> str:
        try:
            self._tick()
        except Exception:
            pass
        return self.reason

    def check(self):
        """主线程心跳调用：若看门狗处于忙碌等待，则在此阻塞等待恢复（期间主线程不点击）；
        真异常返回原因字符串（_heartbeat 会抛 PocPauseError）；恢复后返回空串继续当前步骤。"""
        if self._clock_frozen:
            return ""
        while not self._stop.is_set() and not self.reason:
            if self.in_quiet:
                break
            if self.state == "busy":
                time.sleep(0.15)
                continue
            break
        return self.reason

    def ensure_ok(self, done: int = 0, total: int = 0):
        r = self.check()
        if r:
            raise PocPauseError(r, done=done, total=total)
        self.touch()