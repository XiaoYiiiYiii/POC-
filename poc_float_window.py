# -*- coding: utf-8 -*-
"""POC 出入库助手 · 日志控制浮窗（独立进程）。

- 独立进程：与主界面（poc_assistant.py）不同进程，主界面假死时仍可操作；主界面退出时浮窗自动退出。
- 深色窄条、始终置顶、无边框圆角、可拖动；带『锁定/解锁』防误触、可最小化成状态小条、可调透明度、默认停屏幕右侧。
- 与主程序只通过 `_poc_data/float/` 下文件通信（见 poc_float_ipc.py）：
    state.json   主程序每 ≤1s 原子写（当前动作/进度/今日统计/POC 连接/仓库方向日期/三灯/速度/缓存/耗时）
    stop.flag    浮窗写：急停 abort / 本单录完后停止 after_current → 主程序检查点 1 秒内读取生效，生效后删除
    cmd/         浮窗写命令（校准窗口/重连 POC/重启 POC 连接/清理日志/退出助手/设速度/日志留痕）→ 主程序后台线程消费
    logs/…       主程序运行日志文件：浮窗直接 tail 最新 500 行着色显示
"""
from __future__ import annotations

import json
import os
import re
import sys
import threading
import time
import zipfile
from datetime import datetime

import tkinter as tk
from tkinter import font as tkfont

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import poc_float_ipc as ipc  # noqa: E402

# ---------------- 深色配色（参考 HSLegendArriver 悬浮窗） ----------------
BG = "#14171D"          # 窗口底
CARD = "#1B2028"        # 卡片
CARD2 = "#232A35"       # 次级卡片 / 按钮底
BORDER = "#2C3542"
LOGBG = "#0E1116"
TEXT = "#E8ECF3"
MUTED = "#8B95A7"
SUBTLE = "#5E6878"
RED = "#E5484D"
RED_D = "#B2363A"
YELLOW = "#E2B23C"
YELLOW_D = "#B98D1F"
BLUE = "#3B82F6"
BLUE_D = "#2563C9"
GREEN = "#2FA36B"
GREEN_D = "#227A50"
GRAY = "#39424F"
GRAY_D = "#2A313C"
ORANGE = "#E08A2E"
ORANGE_D = "#B56A1C"
OK = "#3FD07A"
WARN = "#E8B84B"
BAD = "#F0605A"
DIS = "#4A5364"

FONT_FAMILY = "Microsoft YaHei UI"
WIN_W = 306
PAD = 10

PREFS_FILE = os.path.join(ipc.FLOAT_ROOT, "ui_prefs.json")
DIAG_PREFIX = "diagnose_"


# ============================================================ 工具函数
def _now_hms() -> str:
    return datetime.now().strftime("%H:%M:%S")


def _load_prefs() -> dict:
    d = ipc.read_json(PREFS_FILE, {})
    return d if isinstance(d, dict) else {}


def _save_prefs(d: dict) -> None:
    ipc.ensure_dir()
    ipc._atomic_write_json(PREFS_FILE, d)


def _fmt_pcs(v) -> str:
    try:
        f = float(v or 0)
        return f"{f:g}"
    except Exception:
        return "0"


def _fmt_hms(sec) -> str:
    try:
        sec = int(float(sec or 0))
    except Exception:
        sec = 0
    return f"{sec // 3600:02d}:{(sec % 3600) // 60:02d}:{sec % 60:02d}"


def _light(level: str) -> str:
    return {"ok": OK, "warn": WARN, "bad": BAD}.get(str(level or "").lower(), DIS)


def _classify(msg: str) -> str:
    s = str(msg or "")
    err_kw = ("错误", "失败", "异常", "✘", "ERROR", "Error", "阻断", "未响应", "断开", "中止", "止损")
    warn_kw = ("⚠", "警告", "WARN", "跳过", "待确认", "待核实", "待定", "未通过", "未就绪", "未保存", "待人工", "超时")
    ok_kw = ("成功", "✔", "通过", "已完成", "已保存", "正常", "完成", "已连接", "已生效")
    has_err = any(k in s for k in err_kw)
    has_warn = any(k in s for k in warn_kw)
    has_ok = any(k in s for k in ok_kw)
    if has_err and (has_warn or has_ok):
        return "warn"
    if has_err:
        return "err"
    if has_warn:
        return "warn"
    if has_ok:
        return "ok"
    return "info"


def _parse_log_ts(line: str):
    """把 '2026-12-28 16:59:00 xxx' 拆成 ('16:59:00', 'xxx')；无时间戳原样返回。"""
    m = re.match(r"^(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2}) ?(.*)$", line)
    if m:
        return m.group(2), m.group(3)
    return "", line


# ============================================================ 日志文件 tail
class LogTail:
    """增量跟随主程序当日日志文件，保留最近 max_lines 行。"""

    def __init__(self, max_lines: int = 500):
        self.max_lines = max_lines
        self.path = ""
        self.pos = 0
        self.pending = ""
        self.lines = []   # [(ts, msg, level)]

    def _read_all(self):
        try:
            with open(self.path, "rb") as f:
                data = f.read()
            self.pos = len(data)
            self.pending = ""
            text = data.decode("utf-8", errors="replace")
            ls = [x for x in text.splitlines() if x.strip()]
            ls = ls[-self.max_lines:]
            out = []
            for x in ls:
                ts, msg = _parse_log_ts(x)
                out.append((ts, msg, _classify(msg)))
            self.lines = out
        except Exception:
            self.lines = []

    def poll(self, path: str):
        """返回 ('reload', None) 或 ('append', [新行...]) 或 (None, None)。"""
        if not path or not os.path.exists(path):
            return None, None
        if path != self.path:
            self.path = path
            self._read_all()
            return "reload", None
        try:
            size = os.path.getsize(path)
        except Exception:
            return None, None
        if size < self.pos:
            self._read_all()
            return "reload", None
        if size == self.pos:
            return None, None
        try:
            with open(path, "rb") as f:
                f.seek(self.pos)
                chunk = f.read(size - self.pos)
        except Exception:
            return None, None
        try:
            text = self.pending + chunk.decode("utf-8", errors="replace")
        except Exception:
            text = self.pending
        parts = text.split("\n")
        tail = parts.pop()             # 最后一段可能不完整，留待下次
        self.pending = tail
        self.pos = size - len(tail.encode("utf-8", errors="replace"))
        new = [x for x in parts if x.strip()]
        if not new:
            return None, None
        out = []
        for x in new:
            ts, msg = _parse_log_ts(x)
            out.append((ts, msg, _classify(msg)))
        self.lines.extend(out)
        if len(self.lines) > self.max_lines:
            self.lines = self.lines[-self.max_lines:]
        return "append", out

    def clear_to_now(self):
        """清空显示（不删文件）：只保留之后新追加的行。"""
        self.lines = []
        try:
            self.pos = os.path.getsize(self.path) if self.path and os.path.exists(self.path) else 0
        except Exception:
            self.pos = 0
        self.pending = ""


# ============================================================ 诊断（连接没反应？）
def _poc_cfg():
    try:
        p = os.path.join(HERE, "data", "poc_outbound_config.json")
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def _win_proc_name(pid: int) -> str:
    try:
        import ctypes
        from ctypes import wintypes
        k32 = ctypes.windll.kernel32
        k32.OpenProcess.restype = ctypes.c_void_p
        hp = k32.OpenProcess(0x1000, False, int(pid))
        if not hp:
            return ""
        try:
            buf = ctypes.create_unicode_buffer(520)
            n = wintypes.DWORD(520)
            if ctypes.windll.kernel32.QueryFullProcessImageNameW(ctypes.c_void_p(hp), 0, buf, ctypes.byref(n)):
                return os.path.basename(buf.value)
        finally:
            k32.CloseHandle(ctypes.c_void_p(hp))
    except Exception:
        pass
    return ""


def _collect_popup_text(hwnd: int) -> str:
    """收集弹窗内文字（Static/Button 等子控件 + 标题）。"""
    try:
        import win32gui
        texts = []
        title = win32gui.GetWindowText(hwnd) or ""
        if title:
            texts.append(title)

        def _cb(ch, _l):
            try:
                if win32gui.IsWindowVisible(ch):
                    t = (win32gui.GetWindowText(ch) or "").strip()
                    if t and t not in texts:
                        texts.append(t)
            except Exception:
                pass
            return True
        try:
            win32gui.EnumChildWindows(hwnd, _cb, None)
        except Exception:
            pass
        return " | ".join(texts)[:260]
    except Exception:
        return ""


def run_diagnose(shot_dir: str = None):
    """诊断 POC：进程、主窗口句柄、是否响应、模态弹窗，自动截图并给出结论。
    返回 (lines, shot_path, conclusion)，每项 lines 为 (text, level)。"""
    lines = []
    shot = ""
    try:
        import win32gui
        import win32process
    except Exception as e:
        return [("无法加载 win32gui：%s" % e, "err")], "", "诊断失败：缺少 pywin32"

    cfg = _poc_cfg()
    title = str(cfg.get("poc_window_title") or "POC")
    # 1) 主窗口
    main = 0
    try:
        main = int(win32gui.FindWindow(None, title) or 0)
    except Exception:
        main = 0
    if not main:
        try:
            def _find(h, _l):
                nonlocal main
                try:
                    if win32gui.IsWindowVisible(h) and title.lower() in (win32gui.GetWindowText(h) or "").lower():
                        main = main or h
                except Exception:
                    pass
                return True
            win32gui.EnumWindows(_find, None)
        except Exception:
            pass
    pid = 0
    if main:
        try:
            _, pid = win32process.GetWindowThreadProcessId(main)
        except Exception:
            pid = 0
        pname = _win_proc_name(pid) if pid else ""
        lines.append((f"① POC 进程：存在（PID {pid} · {pname or '未知进程'}）", "ok"))
        lines.append((f"② 主窗口句柄：0x{main:X}「{win32gui.GetWindowText(main) or ''}」可见={'是' if win32gui.IsWindowVisible(main) else '否'}", "ok"))
        # 2) 响应检测
        import ctypes
        k32 = ctypes.windll.kernel32
        res = ctypes.c_size_t(0)
        t0 = time.time()
        try:
            resp = bool(ctypes.windll.user32.SendMessageTimeoutW(
                int(main), 0, 0, 0, 0x0002, 1500, ctypes.byref(res)))
        except Exception:
            resp = True
        dt = (time.time() - t0) * 1000
        hung = False
        try:
            hung = bool(ctypes.windll.user32.IsHungAppWindow(int(main)))
        except Exception:
            pass
        if resp and not hung:
            lines.append((f"③ 窗口响应：正常（WM_NULL 往返 {dt:.0f} ms）", "ok"))
        else:
            lines.append((f"③ 窗口响应：异常！{'无响应' if not resp else '系统标记为未响应(Not Responding)'}（{dt:.0f} ms）", "err"))
        # 3) 模态弹窗
        popups = []
        try:
            def _enum_popup(h, _l):
                try:
                    if h == main or not win32gui.IsWindowVisible(h):
                        return True
                    _, p2 = win32process.GetWindowThreadProcessId(h)
                    if p2 == pid:
                        popups.append(h)
                except Exception:
                    pass
                return True
            win32gui.EnumWindows(_enum_popup, None)
        except Exception:
            pass
        modal_desc = []
        for h in popups[:4]:
            txt = _collect_popup_text(h)
            modal_desc.append(txt or f"(0x{h:X})")
        main_enabled = True
        try:
            main_enabled = bool(win32gui.IsWindowEnabled(main))
        except Exception:
            pass
        if modal_desc:
            lines.append((f"④ 疑似模态弹窗：{len(modal_desc)} 个 → " + " ｜ ".join(modal_desc), "err"))
        elif not main_enabled:
            lines.append(("④ 疑似模态弹窗：主窗口被禁用（有隐藏模态框挡住），但未枚举到弹窗文字", "warn"))
        else:
            lines.append(("④ 模态弹窗：无", "ok"))
    else:
        lines.append((f"① POC 主窗口未找到（按标题「{title}」查找，句柄=0）", "err"))
        lines.append(("② POC 进程：无法定位（窗口不存在）", "err"))
        lines.append(("③ 窗口响应：—（无窗口）", "warn"))

    # 4) 截图
    try:
        from PIL import ImageGrab
        d = shot_dir or ipc.FLOAT_ROOT
        os.makedirs(d, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        shot = os.path.join(d, f"{DIAG_PREFIX}{stamp}.png")
        im = ImageGrab.grab()
        if main:
            try:
                l, t, r, b = win32gui.GetWindowRect(main)
                W, H = im.size
                l, t, r, b = max(0, l), max(0, t), min(W, r), min(H, b)
                if r - l > 50 and b - t > 50:
                    im = im.crop((l, t, r, b))
            except Exception:
                pass
        im.save(shot)
        lines.append((f"⑤ 自动截图：{shot}", "info"))
    except Exception as e:
        lines.append((f"⑤ 自动截图失败：{e}", "warn"))

    # 5) 结论
    if not main:
        concl = "结论：POC 没打开或主窗口不在（进程/窗口都找不到）→ 请先启动并登录 POC 原料管理，再点『重连 POC』。"
        lvl = "err"
    elif not resp or hung:
        if modal_desc:
            concl = "结论：POC 被模态弹窗挡住/卡住无响应 → 先到 POC 里处理该弹窗（" + modal_desc[0][:80] + "），再点『重连 POC』。"
        else:
            concl = "结论：POC 进程在但窗口无响应（可能卡死或正在加载大量数据）→ 稍候再点『连接没反应？』复测；仍无响应请在 POC 里手动操作一步，或重启 POC 后点『重启 POC 连接』。"
        lvl = "err"
    elif modal_desc:
        concl = "结论：POC 主窗正常，但存在模态弹窗（" + modal_desc[0][:90] + "）→ 关掉该弹窗，助手才能继续点击。"
        lvl = "warn"
    else:
        concl = "结论：POC 进程/窗口/响应都正常，无模态弹窗 → 若助手仍连不上，点『重连 POC』或『重启 POC 连接』；必要时重启助手。"
        lvl = "ok"
    lines.append((concl, lvl))
    return lines, shot, concl


# ============================================================ 深色自绘滑条
class NeonSlider(tk.Canvas):
    """tk.Scale 在 Windows 深色底上轨道与滑块几乎不可见，这里用 Canvas 自绘：
    深灰轨道 + 彩色已选段 + 亮色圆形滑块；接口兼容 .get()/.set(v)。"""

    def __init__(self, master, from_, to, value=0.0, resolution=0.05, accent="#58A6FF",
                 on_change=None, on_release=None, height=20, bg=None, **kw):
        super().__init__(master, height=height, bg=bg or CARD, highlightthickness=0, bd=0,
                         cursor="hand2", **kw)
        self.from_, self.to = float(from_), float(to)
        self.resolution = float(resolution or 0.05)
        self.value = max(self.from_, min(self.to, float(value)))
        self.accent = accent
        self.on_change = on_change
        self.on_release = on_release
        self._drag = False
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Button-1>", self._press)
        self.bind("<B1-Motion>", self._motion)
        self.bind("<ButtonRelease-1>", self._release)

    def _geom(self):
        return max(1, self.winfo_width()), max(1, self.winfo_height()), 8

    def _draw(self):
        try:
            self.delete("all")
            w, h, pad = self._geom()
            cy = h // 2
            t0, t1 = pad, max(pad + 4, w - pad)
            span = self.to - self.from_
            frac = (self.value - self.from_) / span if span > 0 else 0.0
            kx = t0 + (t1 - t0) * frac
            self.create_line(t0, cy, t1, cy, fill="#2A3342", width=5, capstyle="round")
            if kx > t0 + 1:
                self.create_line(t0, cy, kx, cy, fill=self.accent, width=5, capstyle="round")
            r = 6
            self.create_oval(kx - r, cy - r, kx + r, cy + r, fill="#EAF2FF", outline=self.accent, width=2)
        except Exception:
            pass

    def get(self):
        return self.value

    def set(self, v, notify=False):
        try:
            v = max(self.from_, min(self.to, float(v)))
        except Exception:
            return
        self.value = v
        self._draw()
        if notify and self.on_change:
            try:
                self.on_change(v)
            except Exception:
                pass

    def _from_x(self, x):
        w, h, pad = self._geom()
        t0, t1 = pad, max(pad + 4, w - pad)
        frac = max(0.0, min(1.0, (x - t0) / float(t1 - t0)))
        v = self.from_ + frac * (self.to - self.from_)
        steps = round((v - self.from_) / self.resolution)
        v = self.from_ + steps * self.resolution
        return max(self.from_, min(self.to, round(v, 4)))

    def _press(self, e):
        self._drag = True
        self.set(self._from_x(e.x), notify=True)

    def _motion(self, e):
        if self._drag:
            self.set(self._from_x(e.x), notify=True)

    def _release(self, _e):
        if not self._drag:
            return
        self._drag = False
        if self.on_release:
            try:
                self.on_release()
            except Exception:
                pass


# ============================================================ 浮窗主类
class FloatWindow:
    def __init__(self, root: tk.Tk, owner_pid: int = 0, manual: bool = False):
        self.root = root
        self.owner_pid = int(owner_pid or 0)
        self.manual = bool(manual)
        self.prefs = _load_prefs()
        self.alpha = float(self.prefs.get("alpha") or 0.96)
        self.alpha = max(0.40, min(1.0, self.alpha))
        self.locked = bool(self.prefs.get("locked", False))
        self.minimized = bool(self.prefs.get("minimized", False))
        self.drag = {"on": False, "dx": 0, "dy": 0}
        self.state = {}
        self._last_alive_check = 0.0
        self._dead_ticks = 0
        self._log_tail = LogTail(500)
        self._speed_dirty_until = 0.0
        self._speed_var = tk.DoubleVar(value=0.30)
        self._alpha_var = tk.DoubleVar(value=self.alpha * 100)
        self._log_widget = None
        self._closing = False
        self._diag_running = False
        self._poc_ok = None

        self._setup_window()
        self._build_ui()
        try:
            if self.minimized:
                self.body.pack_forget()
                self.strip.pack(fill="x")
            else:
                self.strip.pack_forget()
                self.body.pack(fill="both", expand=True)
            self.lock_btn.configure(text=("🔓 解锁" if self.locked else "🔒 锁定"))
        except Exception:
            pass
        self._apply_prefs_geometry()
        self._apply_alpha()
        self.root.after(100, self._initial_refresh)
        self.root.after(300, self._tick)

    # ---------------- 窗口外壳 ----------------
    def _setup_window(self):
        r = self.root
        r.overrideredirect(True)
        r.configure(bg=BG)
        try:
            r.attributes("-topmost", True)
        except Exception:
            pass
        try:
            r.wm_attributes("-toolwindow", True)
        except Exception:
            pass
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
        r.bind("<Escape>", lambda e: None)

    def _hwnd(self):
        try:
            import ctypes
            h = int(self.root.winfo_id())
            p = ctypes.windll.user32.GetParent(h)
            return int(p or h)
        except Exception:
            return 0

    def _apply_round_region(self, w, h, radius=14):
        try:
            import ctypes
            hwnd = self._hwnd()
            if not hwnd:
                return
            rgn = ctypes.windll.gdi32.CreateRoundRectRgn(0, 0, int(w) + 1, int(h) + 1,
                                                         int(radius) * 2, int(radius) * 2)
            ctypes.windll.user32.SetWindowRgn(hwnd, rgn, True)
        except Exception:
            pass

    def _keep_top(self):
        try:
            self.root.attributes("-topmost", True)
        except Exception:
            pass

    def _apply_prefs_geometry(self):
        W = WIN_W
        H = 36 if self.minimized else self._expanded_height()
        try:
            sw = self.root.winfo_screenwidth()
        except Exception:
            sw = 1920
        x = self.prefs.get("x")
        y = self.prefs.get("y")
        try:
            x = int(x); y = int(y)
            if x < 0 or x > sw - 80:
                raise ValueError
        except Exception:
            x = sw - W - 14
            y = 46
        self.root.geometry(f"{W}x{H}+{x}+{y}")
        self.root.update_idletasks()
        self._apply_round_region(W, H, 14)
        self.prefs["x"], self.prefs["y"] = x, y

    def _expanded_height(self):
        try:
            self.root.update_idletasks()
            h = max(420, int(self.root.winfo_reqheight()))
        except Exception:
            h = 760
        return h

    def _apply_alpha(self):
        try:
            self.root.attributes("-alpha", float(self.alpha))
        except Exception:
            pass

    def _save_pos(self):
        try:
            self.prefs["x"] = self.root.winfo_x()
            self.prefs["y"] = self.root.winfo_y()
            self.prefs["alpha"] = round(self.alpha, 3)
            self.prefs["locked"] = bool(self.locked)
            self.prefs["minimized"] = bool(self.minimized)
            _save_prefs(self.prefs)
        except Exception:
            pass

    # ---------------- 拖动 ----------------
    def _bind_drag(self, w):
        w.bind("<ButtonPress-1>", self._drag_start, add="+")
        w.bind("<B1-Motion>", self._drag_move, add="+")
        w.bind("<ButtonRelease-1>", self._drag_end, add="+")

    def _drag_start(self, e):
        if self.locked:
            return
        self.drag["on"] = True
        self.drag["dx"] = e.x_root - self.root.winfo_x()
        self.drag["dy"] = e.y_root - self.root.winfo_y()

    def _drag_move(self, e):
        if not self.drag["on"] or self.locked:
            return
        x = e.x_root - self.drag["dx"]
        y = e.y_root - self.drag["dy"]
        try:
            sw = self.root.winfo_screenwidth()
            sh = self.root.winfo_screenheight()
            x = max(-40, min(sw - 60, x))
            y = max(0, min(sh - 40, y))
        except Exception:
            pass
        self.root.geometry(f"+{int(x)}+{int(y)}")

    def _drag_end(self, _e):
        if self.drag["on"]:
            self.drag["on"] = False
            self._save_pos()

    # ---------------- 界面构建 ----------------
    def _font(self, size=9, bold=False):
        try:
            return (FONT_FAMILY, size, "bold" if bold else "normal")
        except Exception:
            return ("Segoe UI", size)

    def _build_ui(self):
        root = self.root
        # ---- 最小化状态小条 ----
        self.strip = tk.Frame(root, bg=CARD2, height=36)
        self.strip.pack(fill="x")
        self.strip_dot = tk.Label(self.strip, text="●", bg=CARD2, fg=DIS, font=self._font(11, True))
        self.strip_dot.pack(side="left", padx=(12, 4))
        self.strip_lbl = tk.Label(self.strip, text="POC 出入库助手 · 等待连接", bg=CARD2, fg=TEXT,
                                  font=self._font(9, True), anchor="w")
        self.strip_lbl.pack(side="left", fill="x", expand=True)
        self.strip_btn = tk.Label(self.strip, text="▢ 展开", bg=CARD2, fg="#9CC4FF",
                                  font=self._font(9), cursor="hand2", padx=8)
        self.strip_btn.pack(side="right", padx=(4, 10))
        self.strip_btn.bind("<Button-1>", lambda e: self._toggle_min())
        self._bind_drag(self.strip)
        self._bind_drag(self.strip_lbl)
        self._bind_drag(self.strip_dot)

        # ---- 主体 ----
        self.body = tk.Frame(root, bg=BG)
        self.body.pack(fill="both", expand=True)

        # 标题栏
        hdr = tk.Frame(self.body, bg=BG)
        hdr.pack(fill="x", padx=PAD, pady=(8, 4))
        self.title_lbl = tk.Label(hdr, text="POC 日志浮窗", bg=BG, fg="#F0C36D",
                                  font=self._font(11, True), anchor="w")
        self.title_lbl.pack(side="left")
        self._bind_drag(hdr)
        self._bind_drag(self.title_lbl)
        self.min_btn = self._hdr_btn(hdr, "—", self._toggle_min)
        self.min_btn.pack(side="right", padx=(4, 0))
        self.lock_btn = self._hdr_btn(hdr, "🔒 锁定", self._toggle_lock)
        self.lock_btn.pack(side="right", padx=(4, 0))

        # ============ 状态卡片 ============
        card = tk.Frame(self.body, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        card.pack(fill="x", padx=PAD, pady=(2, 6))

        # 今日统计
        self.today_head = tk.Label(card, text="今日统计", bg=CARD, fg=MUTED, font=self._font(8),
                                   anchor="w")
        self.today_head.pack(fill="x", padx=10, pady=(7, 0))
        self.today_n_lbl = tk.Label(card, text="成功 0 · 失败 0 · 跳过 0", bg=CARD, fg=TEXT,
                                    font=self._font(10, True), anchor="w")
        self.today_n_lbl.pack(fill="x", padx=10, pady=(2, 0))
        self.today_p_lbl = tk.Label(card, text="件数  0 / 0 / 0 · 成功率 —", bg=CARD, fg="#B6C0D2",
                                    font=self._font(8), anchor="w")
        self.today_p_lbl.pack(fill="x", padx=10, pady=(1, 4))

        tk.Frame(card, bg=BORDER, height=1).pack(fill="x", padx=10)

        # POC 连接
        poc_row = tk.Frame(card, bg=CARD)
        poc_row.pack(fill="x", padx=10, pady=(5, 2))
        self.poc_dot = tk.Label(poc_row, text="●", bg=CARD, fg=DIS, font=self._font(12, True))
        self.poc_dot.pack(side="left")
        self.poc_lbl = tk.Label(poc_row, text="POC 未连接", bg=CARD, fg=TEXT,
                                font=self._font(10, True), anchor="w")
        self.poc_lbl.pack(side="left", padx=(4, 0))

        # 仓库 / 方向 / 日期
        self.ctx_lbl = tk.Label(card, text="仓库：—\n方向：—\n业务日期：—", bg=CARD, fg="#B6C0D2",
                                font=self._font(8), anchor="w", justify="left")
        self.ctx_lbl.pack(fill="x", padx=10, pady=(1, 3))

        # 三灯：看门狗 / 查重 / 数据源
        lamps = tk.Frame(card, bg=CARD)
        lamps.pack(fill="x", padx=10, pady=(0, 4))
        self.lamp_wd = self._make_lamp(lamps, "看门狗")
        self.lamp_dd = self._make_lamp(lamps, "查重")
        self.lamp_ds = self._make_lamp(lamps, "数据源")

        tk.Frame(card, bg=BORDER, height=1).pack(fill="x", padx=10)

        # 操作速度滑条 0.1 ~ 3.0s
        sp_row = tk.Frame(card, bg=CARD)
        sp_row.pack(fill="x", padx=10, pady=(5, 1))
        tk.Label(sp_row, text="操作速度", bg=CARD, fg=MUTED, font=self._font(8)).pack(side="left")
        self.speed_val_lbl = tk.Label(sp_row, text="0.30s", bg=CARD, fg="#9CC4FF",
                                      font=self._font(8, True))
        self.speed_val_lbl.pack(side="right")
        self.speed_scale = NeonSlider(card, from_=ipc.SPEED_MIN, to=ipc.SPEED_MAX, value=0.30,
                                      resolution=0.05, accent="#58A6FF",
                                      on_change=self._on_speed_move, on_release=self._on_speed_release)
        self.speed_scale.pack(fill="x", padx=10, pady=(0, 2))
        self._speed_var = self.speed_scale

        # 透明度滑条 40% ~ 100%
        al_row = tk.Frame(card, bg=CARD)
        al_row.pack(fill="x", padx=10, pady=(2, 1))
        tk.Label(al_row, text="不透明度", bg=CARD, fg=MUTED, font=self._font(8)).pack(side="left")
        self.alpha_val_lbl = tk.Label(al_row, text=f"{int(self.alpha * 100)}%", bg=CARD, fg=MUTED,
                                      font=self._font(8))
        self.alpha_val_lbl.pack(side="right")
        self.alpha_scale = NeonSlider(card, from_=40, to=100, value=self.alpha * 100,
                                      resolution=1, accent="#9AA9BF",
                                      on_change=self._on_alpha_move)
        self.alpha_scale.pack(fill="x", padx=10, pady=(0, 6))
        self._alpha_var = self.alpha_scale

        # ============ 启动控制区（空闲：开始录入 / 预演开始；运行中：暂停（F9）；暂停：继续） ============
        start_card = tk.Frame(self.body, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        start_card.pack(fill="x", padx=PAD, pady=(0, 4))
        self.start_info_lbl = tk.Label(
            start_card, text="方向：— ｜ 仓库：—\n业务日期：— ｜ 待录 0 条 / 0 件",
            bg=CARD, fg="#B6C0D2", font=self._font(8), anchor="w", justify="left")
        self.start_info_lbl.pack(fill="x", padx=10, pady=(6, 3))
        self.btn_start = tk.Button(start_card, text="▶ 开始录入", bg=GREEN, fg="#FFFFFF",
                                   activebackground=GREEN_D, activeforeground="#FFFFFF",
                                   disabledforeground=DIS, font=self._font(10, True), relief="flat", bd=0,
                                   highlightthickness=0, cursor="hand2", command=self._on_start_main,
                                   height=1, pady=6)
        self.btn_start.pack(fill="x", padx=8, pady=(0, 4))
        self.btn_rehearsal = tk.Button(start_card, text="预演开始（只填不存）", bg=CARD2, fg="#9FE3BE",
                                       activebackground=GRAY_D, activeforeground="#FFFFFF",
                                       disabledforeground=DIS, font=self._font(9, True), relief="flat", bd=0,
                                       highlightthickness=0, cursor="hand2", command=self._on_start_rehearsal,
                                       height=1, pady=4)
        self.btn_rehearsal.pack(fill="x", padx=8, pady=(0, 6))

        # ============ 操作按钮 ============
        btns = tk.Frame(self.body, bg=BG)
        btns.pack(fill="x", padx=PAD, pady=(0, 4))
        btns.grid_columnconfigure(0, weight=1, uniform="b")
        btns.grid_columnconfigure(1, weight=1, uniform="b")

        def grid_btn(row, col, text, bg, bg_d, fg, cmd, colspan=1, pady=(0, 5), fsize=9):
            b = tk.Button(btns, text=text, bg=bg, fg=fg, activebackground=bg_d, activeforeground=fg,
                          font=self._font(fsize, True), relief="flat", bd=0, highlightthickness=0,
                          cursor="hand2", command=cmd, height=1, padx=4, pady=5)
            b.grid(row=row, column=col, columnspan=colspan, sticky="nsew",
                   padx=(0, 3) if col == 0 and colspan == 1 else ((3, 0) if colspan == 1 else (0, 0)),
                   pady=pady)
            return b

        self.btn_abort = grid_btn(0, 0, "■ 急停", RED, RED_D, "#FFFFFF", self._on_abort)
        self.btn_after = grid_btn(0, 1, "⏹ 本单录完后停止", YELLOW, YELLOW_D, "#1B1B1B", self._on_after_current)
        self.btn_calib = grid_btn(1, 0, "◎ 校准窗口", BLUE, BLUE_D, "#FFFFFF", lambda: self._cmd("calibrate_window", "校准窗口"))
        self.btn_reconn = grid_btn(1, 1, "↻ 重连 POC", BLUE, BLUE_D, "#FFFFFF", lambda: self._cmd("reconnect_poc", "重连 POC"))
        self.btn_save = grid_btn(2, 0, "💾 保存日志", GREEN, GREEN_D, "#FFFFFF", self._on_save_log)
        self.btn_open = grid_btn(2, 1, "📁 打开日志文件夹", GRAY, GRAY_D, TEXT, self._on_open_log_dir)
        self.btn_clean = grid_btn(3, 0, "🧹 清理日志", GRAY, GRAY_D, TEXT, self._on_clean_logs)
        self.btn_exit_float = grid_btn(3, 1, "✕ 退出浮窗", GRAY, GRAY_D, TEXT, self._on_exit_float)
        grid_btn(4, 0, "📦 导出本次出错截屏与日志（zip）", BLUE, BLUE_D, "#FFFFFF",
                 self._on_export_zip, colspan=2)
        grid_btn(5, 0, "⟳ 重启 POC 连接", YELLOW, YELLOW_D, "#1B1B1B",
                 lambda: self._cmd("restart_poc_connection", "重启 POC 连接"), colspan=2)
        grid_btn(6, 0, "⏻ 退出助手", RED, RED_D, "#FFFFFF", self._on_exit_assistant, colspan=2)
        grid_btn(7, 0, "？ 连接没反应？", ORANGE, ORANGE_D, "#1B1B1B", self._on_diagnose,
                 colspan=2, pady=(0, 2))

        # ============ 当前动作 + 实时日志 ============
        log_card = tk.Frame(self.body, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        log_card.pack(fill="both", expand=True, padx=PAD, pady=(0, 6))
        self.action_lbl = tk.Label(log_card, text="空闲 · 等待开始", bg=CARD, fg=TEXT,
                                   font=self._font(12, True), anchor="w", justify="left",
                                   wraplength=WIN_W - 36)
        self.action_lbl.pack(fill="x", padx=10, pady=(8, 3))

        lh = tk.Frame(log_card, bg=CARD)
        lh.pack(fill="x", padx=10, pady=(0, 3))
        tk.Label(lh, text="执行日志", bg=CARD, fg=MUTED, font=self._font(8)).pack(side="left")
        clr = tk.Label(lh, text="清空显示", bg=CARD, fg="#9CC4FF", font=self._font(8), cursor="hand2")
        clr.pack(side="right")
        clr.bind("<Button-1>", lambda e: self._on_clear_display())

        logwrap = tk.Frame(log_card, bg=LOGBG)
        logwrap.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self._log_widget = tk.Text(logwrap, height=14, width=34, wrap="word", bg=LOGBG, fg=TEXT,
                                   insertbackground=TEXT, relief="flat", bd=0, highlightthickness=0,
                                   font=self._font(8), spacing1=1, spacing3=1, padx=6, pady=5)
        sb = tk.Scrollbar(logwrap, orient="vertical", command=self._log_widget.yview)
        self._log_widget.configure(yscrollcommand=sb.set, state="disabled")
        self._log_widget.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self._log_widget.tag_configure("info", foreground="#E8ECF3")
        self._log_widget.tag_configure("warn", foreground="#F2C766")
        self._log_widget.tag_configure("err", foreground="#FF7B72")
        self._log_widget.tag_configure("ok", foreground="#6EE7A0")
        self._log_widget.tag_configure("ts", foreground="#7B8698")
        self._log_widget.tag_configure("diag", foreground="#FFB86B")
        self._log_widget.tag_configure("bold", font=self._font(8, True))

        # 底部信息
        self.foot_lbl = tk.Label(self.body, text="v—", bg=BG, fg=SUBTLE, font=self._font(7),
                                 anchor="w")
        self.foot_lbl.pack(fill="x", padx=PAD, pady=(0, 5))

    def _hdr_btn(self, parent, text, cmd):
        b = tk.Label(parent, text=text, bg=BG, fg="#B6C0D2", font=self._font(8), cursor="hand2",
                     padx=6, pady=2)
        b.bind("<Button-1>", lambda e: cmd())
        b.bind("<Enter>", lambda e: b.configure(fg="#FFFFFF"))
        b.bind("<Leave>", lambda e: b.configure(fg="#B6C0D2"))
        return b

    def _make_lamp(self, parent, name):
        f = tk.Frame(parent, bg=CARD)
        f.pack(side="left", fill="x", expand=True)
        dot = tk.Label(f, text="●", bg=CARD, fg=DIS, font=self._font(8))
        dot.pack(side="left")
        lbl = tk.Label(f, text=f"{name} —", bg=CARD, fg="#B6C0D2", font=self._font(8))
        lbl.pack(side="left", padx=(2, 0))
        return {"dot": dot, "lbl": lbl, "name": name}

    # ---------------- 本地日志显示 ----------------
    def _log_line(self, text: str, level: str = "info", ts: str = None):
        w = self._log_widget
        if w is None:
            return
        ts = ts if ts is not None else _now_hms()
        try:
            w.configure(state="normal")
            if ts:
                w.insert("end", ts + " ", ("ts",))
            w.insert("end", str(text) + "\n", (level or "info",))
            # 保留最近 500 行
            cnt = int(w.index("end-1c").split(".")[0])
            if cnt > 520:
                w.delete("1.0", f"{cnt - 500}.0")
            w.see("end")
            w.configure(state="disabled")
        except Exception:
            pass

    def _render_log_all(self):
        w = self._log_widget
        if w is None:
            return
        try:
            w.configure(state="normal")
            w.delete("1.0", "end")
            for ts, msg, lvl in self._log_tail.lines:
                if ts:
                    w.insert("end", ts + " ", ("ts",))
                w.insert("end", msg + "\n", (lvl,))
            w.see("end")
            w.configure(state="disabled")
        except Exception:
            pass

    def _on_clear_display(self):
        self._log_tail.clear_to_now()
        try:
            self._log_widget.configure(state="normal")
            self._log_widget.delete("1.0", "end")
            self._log_widget.configure(state="disabled")
        except Exception:
            pass
        self._notify_main("log", text="[浮窗] 点击『清空显示』（只清浮窗显示，不删日志文件）")

    # ---------------- 锁定 / 最小化 / 透明度 ----------------
    def _toggle_lock(self):
        self.locked = not self.locked
        try:
            self.lock_btn.configure(text=("🔓 解锁" if self.locked else "🔒 锁定"))
        except Exception:
            pass
        self._save_pos()

    def _toggle_min(self):
        self.minimized = not self.minimized
        try:
            if self.minimized:
                self.body.pack_forget()
                self.strip.pack(fill="x")
            else:
                self.strip.pack_forget()
                self.body.pack(fill="both", expand=True)
        except Exception:
            pass
        self._save_pos()
        self._apply_prefs_geometry()

    def _on_alpha_move(self, v):
        try:
            self.alpha = max(0.40, min(1.0, float(v) / 100.0))
            self._apply_alpha()
            self.alpha_val_lbl.configure(text=f"{int(round(self.alpha * 100))}%")
            self._save_pos()          # 透明度立即落盘，重启浮窗后保持
        except Exception:
            pass

    def _on_speed_move(self, v):
        try:
            self.speed_val_lbl.configure(text=f"{float(v):.2f}s")
        except Exception:
            pass

    def _on_speed_release(self, _e=None):
        try:
            val = round(float(self._speed_var.get()), 2)
        except Exception:
            return
        self._speed_dirty_until = time.time() + 3.0
        self._notify_main("log", text=f"[浮窗] 操作速度滑条 → {val:.2f}s（最小动作间隔），已提交给助手")
        self._cmd("set_speed", "设置操作速度 %.2fs" % val, value=val)

    # ---------------- 给主程序发消息 ----------------
    def _notify_main(self, cmd: str, text: str = "", **kw):
        ipc.append_action_log(text or cmd)
        try:
            ipc.send_cmd(cmd, text=text, **kw)
        except Exception:
            pass

    def _cmd(self, name: str, label: str, **kw):
        self._log_line(f"→ {label}", "info")
        self._notify_main(name, text=f"[浮窗] 点击『{label}』", **kw)

    # ---------------- 启动控制（command.json 统一命令通道） ----------------
    def _phase(self) -> str:
        """归一化阶段：idle / running / paused / stopping（主程序写回 state.json.phase）。"""
        st = self.state or {}
        ph = str(st.get("phase") or "").strip().lower()
        if ph in ("idle", "running", "paused", "stopping"):
            return ph
        s = str(st.get("state") or "idle").strip().lower()
        if s in ("idle", ""):
            return "idle"
        if s in ("paused", "step", "pause_pending"):
            return "paused"
        if s in ("stop_pending", "stopping", "stopped"):
            return "stopping"
        return "running"

    def _pending_info(self) -> dict:
        st = self.state or {}
        p = st.get("pending") or {}
        ctx = st.get("ctx") or {}
        try:
            n = int(p.get("n") or 0)
        except Exception:
            n = 0
        try:
            pcs = float(p.get("pcs") or 0)
        except Exception:
            pcs = 0.0
        return {
            "n": n, "pcs": pcs,
            "title": str(p.get("title") or ""),
            "direction": str(p.get("direction") or ctx.get("direction") or ""),
            "warehouse": str(p.get("warehouse") or ctx.get("warehouse") or ""),
            "biz_date": str(p.get("biz_date") or ctx.get("biz_date") or ""),
        }

    def _send_command(self, action: str, label: str):
        """浮窗 → 主程序：command.json（action + 时间戳）；同时在主日志留带时间戳的记录。"""
        ok = ipc.write_command(action, src="float", ui=label)
        ipc.append_action_log(f"command.json → action={action}（{label}）")
        self._log_line(f"→ {label}（command.json action={action} {'已下发' if ok else '写入失败'}）",
                       "info" if ok else "err")
        self._notify_main("log", text=f"[浮窗] 点击『{label}』→ command.json action={action}")
        return ok

    def _on_start_main(self):
        """绿色通栏主按钮：空闲=开始录入（确认后下发 start）；运行中=暂停（F9）；暂停=继续。"""
        ph = self._phase()
        if ph == "running":
            self._send_command("pause", "暂停（F9）")
            return
        if ph == "paused":
            self._send_command("resume", "继续")
            return
        if ph != "idle":
            self._log_line("⏳ 正在停止收尾中，暂不能开始，请稍候…", "warn")
            return
        info = self._pending_info()
        tip = (f"模式：正式模式（保存草稿，不自动审核）\n"
               f"方向：{info['direction'] or '—'}\n"
               f"仓库：{info['warehouse'] or '—'}\n"
               f"业务日期：{info['biz_date'] or '—'}\n"
               f"待录：{info['n']} 条 / {_fmt_pcs(info['pcs'])} 件\n\n确认开始录入吗？")
        if not self._confirm("开始录入（正式）", tip):
            self._log_line("已取消『开始录入』", "info")
            ipc.append_action_log("开始录入 → 用户取消确认框")
            self._notify_main("log", text="[浮窗] 『开始录入』确认框点了取消，未下发命令")
            return
        self._send_command("start", "开始录入（正式：保存草稿不审核）")

    def _on_start_rehearsal(self):
        """次级按钮：预演开始（只填不存）→ 确认后下发 start_rehearsal。"""
        ph = self._phase()
        if ph != "idle":
            self._log_line("运行中/停止中不能重复开始（预演按钮已置灰）", "warn")
            return
        info = self._pending_info()
        tip = (f"模式：预演模式（只填不保存，不点保存/审核/不生成单号）\n"
               f"方向：{info['direction'] or '—'}\n"
               f"仓库：{info['warehouse'] or '—'}\n"
               f"业务日期：{info['biz_date'] or '—'}\n"
               f"待录：{info['n']} 条 / {_fmt_pcs(info['pcs'])} 件\n\n确认开始预演吗？")
        if not self._confirm("预演开始（只填不存）", tip):
            self._log_line("已取消『预演开始』", "info")
            ipc.append_action_log("预演开始 → 用户取消确认框")
            self._notify_main("log", text="[浮窗] 『预演开始』确认框点了取消，未下发命令")
            return
        self._send_command("start_rehearsal", "预演开始（只填不存）")

    def _set_btn(self, btn, text, bg, bg_d, fg, normal=True):
        cfg = (text, bg, bg_d, fg, bool(normal))
        if getattr(btn, "_last_cfg", None) == cfg:
            return
        try:
            btn.configure(text=text, bg=bg, activebackground=bg_d, fg=fg, activeforeground=fg,
                          disabledforeground=DIS, state=("normal" if normal else "disabled"),
                          cursor=("hand2" if normal else "arrow"))
            btn._last_cfg = cfg
        except Exception:
            pass

    def _tick_start_controls(self):
        ph = self._phase()
        info = self._pending_info()
        try:
            self.start_info_lbl.configure(
                text=f"方向：{info['direction'] or '—'} ｜ 仓库：{info['warehouse'] or '—'}\n"
                     f"业务日期：{info['biz_date'] or '—'} ｜ 待录 {info['n']} 条 / {_fmt_pcs(info['pcs'])} 件")
        except Exception:
            pass
        if ph == "idle":
            self._set_btn(self.btn_start, "▶ 开始录入", GREEN, GREEN_D, "#FFFFFF", normal=True)
            self._set_btn(self.btn_rehearsal, "预演开始（只填不存）", CARD2, GRAY_D, "#9FE3BE", normal=True)
        elif ph == "running":
            self._set_btn(self.btn_start, "⏸ 暂停（F9）", BLUE, BLUE_D, "#FFFFFF", normal=True)
            self._set_btn(self.btn_rehearsal, "预演开始（只填不存）", GRAY_D, GRAY_D, DIS, normal=False)
        elif ph == "paused":
            self._set_btn(self.btn_start, "▶ 继续", GREEN, GREEN_D, "#FFFFFF", normal=True)
            self._set_btn(self.btn_rehearsal, "预演开始（只填不存）", GRAY_D, GRAY_D, DIS, normal=False)
        else:       # stopping
            self._set_btn(self.btn_start, "⏳ 停止中…", GRAY, GRAY_D, DIS, normal=False)
            self._set_btn(self.btn_rehearsal, "预演开始（只填不存）", GRAY_D, GRAY_D, DIS, normal=False)
        can_stop = ph in ("running", "paused")
        self._set_btn(self.btn_abort, "■ 急停", RED if can_stop else GRAY, RED_D if can_stop else GRAY_D,
                      "#FFFFFF" if can_stop else DIS, normal=can_stop)
        self._set_btn(self.btn_after, "⏹ 本单录完后停止", YELLOW if can_stop else GRAY,
                      YELLOW_D if can_stop else GRAY_D, "#1B1B1B" if can_stop else DIS, normal=can_stop)

    # ---------------- 按钮动作 ----------------
    def _on_abort(self):
        ok = ipc.write_command("abort", src="float", ui="急停")
        # stop.flag 兜底：运行检查点直接读文件，主程序假死时 1 秒内照样生效
        ipc.write_stop_flag("abort", src="float", extra="浮窗急停")
        ipc.append_action_log("急停 → command.json(abort) + stop.flag(abort)")
        self._log_line("■ 急停：已写 command.json(abort)（并写 stop.flag 兜底），助手将在 1 秒内停在下一个检查点（保留断点）",
                       "err" if ok else "warn")
        self._notify_main("log", text="[浮窗] 点击『急停』→ command.json action=abort（等同 Esc，保留断点）")

    def _on_after_current(self):
        ok = ipc.write_command("stop_after_current", src="float", ui="本单录完后停止")
        ipc.write_stop_flag("after_current", src="float", extra="浮窗：本单录完后停止")
        ipc.append_action_log("本单录完后停止 → command.json(stop_after_current) + stop.flag(after_current)")
        self._log_line("⏹ 本单录完后停止：已写 command.json(stop_after_current)，当前单据录完保存后停止",
                       "warn" if ok else "err")
        self._notify_main("log", text="[浮窗] 点击『本单录完后停止』→ command.json action=stop_after_current")

    def _today_log_path(self):
        st = self.state or {}
        p = str(st.get("log_path") or "")
        if p and os.path.exists(p):
            return p
        day = datetime.now().strftime("%Y-%m-%d")
        compact = datetime.now().strftime("%Y%m%d")
        p2 = os.path.join(HERE, "_poc_data", "logs", day, f"运行日志_{compact}.txt")
        if os.path.exists(p2):
            return p2
        # 兜底：找最新修改的日志文件
        try:
            root = os.path.join(HERE, "_poc_data", "logs")
            best, bt = "", 0
            for dp, _dn, fns in os.walk(root):
                for fn in fns:
                    if fn.startswith("运行日志_") and fn.endswith(".txt"):
                        fp = os.path.join(dp, fn)
                        mt = os.path.getmtime(fp)
                        if mt > bt:
                            best, bt = fp, mt
            return best
        except Exception:
            return ""

    def _on_save_log(self):
        src = self._today_log_path()
        if not src or not os.path.exists(src):
            self._log_line("✘ 保存日志失败：还没找到今日运行日志文件", "err")
            self._notify_main("log", text="[浮窗] 点击『保存日志』失败：今日运行日志文件不存在")
            return
        try:
            d = os.path.join(HERE, "_poc_data", "saved_logs")
            os.makedirs(d, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            dst = os.path.join(d, f"运行日志_{stamp}.txt")
            with open(src, "rb") as f:
                data = f.read()
            with open(dst, "wb") as f:
                f.write(data)
            self._log_line(f"✔ 保存日志成功：{dst}", "ok")
            self._notify_main("log", text=f"[浮窗] 点击『保存日志』→ 已另存 {dst}")
        except Exception as e:
            self._log_line(f"✘ 保存日志失败：{e}", "err")
            self._notify_main("log", text=f"[浮窗] 点击『保存日志』失败：{e}")

    def _on_open_log_dir(self):
        src = self._today_log_path()
        d = os.path.dirname(src) if src else os.path.join(HERE, "_poc_data", "logs")
        try:
            os.makedirs(d, exist_ok=True)
            os.startfile(d)  # noqa: S606
            self._log_line(f"📁 已打开日志文件夹：{d}", "info")
        except Exception as e:
            self._log_line(f"✘ 打开日志文件夹失败：{e}", "err")
        self._notify_main("log", text=f"[浮窗] 点击『打开日志文件夹』→ {d}")

    def _on_clean_logs(self):
        if not self._confirm("清理日志", "将把当前运行日志归档并清空（截图/断点/台账不动）。\n继续吗？"):
            self._log_line("已取消『清理日志』", "info")
            return
        self._cmd("clean_logs", "清理日志")

    def _on_export_zip(self):
        threading.Thread(target=self._export_zip_worker, daemon=True).start()

    def _export_zip_worker(self):
        try:
            ln = datetime.now()
            stamp = ln.strftime("%Y%m%d_%H%M%S")
            day = ln.strftime("%Y-%m-%d")
            out_dir = os.path.join(HERE, "_poc_data", "error_exports")
            os.makedirs(out_dir, exist_ok=True)
            zpath = os.path.join(out_dir, f"本次错误_{stamp}.zip")
            meta = ipc.FLOAT_ROOT
            files = []
            src_log = self._today_log_path()
            if src_log and os.path.exists(src_log):
                files.append((src_log, "运行日志.txt"))
            # 错误事件 / 自动清理
            for fn in ("adjust_error.log", "自动清理.txt"):
                p = os.path.join(HERE, "_poc_data", "logs", day, fn)
                if os.path.exists(p):
                    files.append((p, fn))
            # 今日失败截图
            fd = os.path.join(HERE, "_poc_data", "screenshots", "fail", day)
            if os.path.isdir(fd):
                for dp, _dn, fns in os.walk(fd):
                    for fn in fns:
                        if fn.lower().endswith((".png", ".jpg", ".jpeg", ".bmp", ".webp")):
                            rel = os.path.relpath(os.path.join(dp, fn), os.path.join(HERE, "_poc_data"))
                            files.append((os.path.join(dp, fn), os.path.join("失败截图", rel)))
            # 诊断截图
            try:
                for fn in sorted(os.listdir(meta)):
                    if fn.startswith(DIAG_PREFIX) and fn.endswith(".png") and day.replace("-", "") in fn:
                        files.append((os.path.join(meta, fn), os.path.join("诊断截图", fn)))
            except Exception:
                pass
            st = self.state or {}
            note = (f"POC 出入库助手 浮窗导出\r\n时间：{ln.strftime('%Y-%m-%d %H:%M:%S')}\r\n"
                    f"状态：{st.get('state', '')} ｜ 当前动作：{st.get('action', '')}\r\n"
                    f"今日统计：{st.get('today')}\r\n仓库/方向/日期：{st.get('ctx')}\r\n"
                    f"POC：{st.get('poc')}\r\n三灯：{st.get('lamps')}\r\n")
            with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
                for fp, arc in files:
                    try:
                        z.write(fp, arc)
                    except Exception:
                        pass
                z.writestr("说明.txt", note.encode("utf-8"))
            self.root.after(0, lambda: self._log_line(f"✔ 已导出：{zpath}（{len(files)} 个文件）", "ok"))
            self._notify_main("log", text=f"[浮窗] 点击『导出本次出错截屏与日志（zip）』→ {zpath}")
        except Exception as e:
            msg = str(e)
            self.root.after(0, lambda: self._log_line(f"✘ 导出失败：{msg}", "err"))
            self._notify_main("log", text=f"[浮窗] 点击『导出 zip』失败：{msg}")

    def _on_exit_assistant(self):
        if not self._confirm("退出助手", "将停止当前任务（如有）并关闭 POC 出入库助手主程序。\n确定退出吗？"):
            self._log_line("已取消『退出助手』", "info")
            return
        self._cmd("exit_assistant", "退出助手")

    def _on_exit_float(self):
        self._notify_main("log", text="[浮窗] 点击『退出浮窗』（不影响助手运行）")
        self._quit()

    def _on_diagnose(self):
        if self._diag_running:
            self._log_line("诊断正在进行中，请稍候…", "warn")
            return
        self._diag_running = True
        self._log_line("？ 开始诊断 POC（进程 / 窗口句柄 / 是否响应 / 模态弹窗 / 自动截图）…", "diag")
        self._notify_main("log", text="[浮窗] 点击『连接没反应？』→ 浮窗独立进程开始诊断 POC")

        def _work():
            try:
                lines, shot, concl = run_diagnose()
            except Exception as e:
                lines, shot, concl = [(f"诊断异常：{e}", "err")], "", f"诊断失败：{e}"
            self.root.after(0, lambda: self._diag_done(lines, shot, concl))
        threading.Thread(target=_work, daemon=True).start()

    def _diag_done(self, lines, shot, concl):
        self._diag_running = False
        for txt, lvl in lines:
            self._log_line(txt, lvl if lvl != "diag" else "diag")
        try:
            ipc.ensure_dir()
            with open(os.path.join(ipc.FLOAT_ROOT, "diagnose_last.txt"), "w", encoding="utf-8") as f:
                f.write("\n".join(t for t, _ in lines))
        except Exception:
            pass
        self._notify_main("log", text="[浮窗] 连接诊断：" + concl)

    # ---------------- 确认框（深色置顶） ----------------
    def _confirm(self, title: str, text: str) -> bool:
        res = {"v": False}
        try:
            top = tk.Toplevel(self.root)
            top.overrideredirect(True)
            top.configure(bg=BORDER)
            try:
                top.attributes("-topmost", True)
            except Exception:
                pass
            w = 286
            try:
                lines = max(1, str(text or "").count("\n") + 1)
            except Exception:
                lines = 4
            h = max(150, 104 + lines * 17)
            try:
                x = self.root.winfo_x() - w - 8
                y = self.root.winfo_y() + 60
                sw = self.root.winfo_screenwidth()
                if x < 4:
                    x = 4
                top.geometry(f"{w}x{h}+{x}+{y}")
            except Exception:
                top.geometry(f"{w}x{h}")
            inner = tk.Frame(top, bg=CARD)
            inner.pack(fill="both", expand=True, padx=1, pady=1)
            tk.Label(inner, text=title, bg=CARD, fg="#F0C36D", font=self._font(10, True)).pack(
                anchor="w", padx=12, pady=(10, 4))
            tk.Label(inner, text=text, bg=CARD, fg=TEXT, font=self._font(8), justify="left",
                     wraplength=w - 26).pack(anchor="w", padx=12)
            row = tk.Frame(inner, bg=CARD)
            row.pack(side="bottom", fill="x", padx=12, pady=10)

            def ok(_e=None):
                res["v"] = True
                try:
                    top.destroy()
                except Exception:
                    pass

            def no(_e=None):
                res["v"] = False
                try:
                    top.destroy()
                except Exception:
                    pass
            b1 = tk.Button(row, text="确定", bg=RED, fg="#FFFFFF", activebackground=RED_D,
                           font=self._font(9, True), relief="flat", bd=0, cursor="hand2",
                           command=ok, padx=14, pady=4)
            b1.pack(side="right")
            b2 = tk.Button(row, text="取消", bg=GRAY, fg=TEXT, activebackground=GRAY_D,
                           font=self._font(9), relief="flat", bd=0, cursor="hand2",
                           command=no, padx=14, pady=4)
            b2.pack(side="right", padx=(0, 8))
            top.update_idletasks()
            try:
                hwnd = int(top.winfo_id())
                import ctypes
                p = ctypes.windll.user32.GetParent(hwnd) or hwnd
                rgn = ctypes.windll.gdi32.CreateRoundRectRgn(0, 0, w + 1, h + 1, 20, 20)
                ctypes.windll.user32.SetWindowRgn(p, rgn, True)
            except Exception:
                pass
            try:
                top.grab_set()
                top.focus_force()
            except Exception:
                pass
            self.root.wait_window(top)
        except Exception:
            return False
        return bool(res["v"])

    # ---------------- 主循环：读状态 + tail 日志 ----------------
    def _initial_refresh(self):
        self._tick_state(force=True)
        self._tick_logs()

    def _tick(self):
        if self._closing:
            return
        try:
            self._tick_state()
        except Exception:
            pass
        try:
            self._tick_logs()
        except Exception:
            pass
        try:
            self._check_owner_alive()
        except Exception:
            pass
        try:
            self.root.after(300, self._tick)
        except Exception:
            pass

    def _check_owner_alive(self):
        now = time.time()
        if now - self._last_alive_check < 1.0:
            return
        self._last_alive_check = now
        pid = self.owner_pid or int((self.state or {}).get("pid") or 0)
        if pid and not self.manual:
            if not ipc.pid_alive(pid):
                self._dead_ticks += 1
                if self._dead_ticks >= 3:
                    self._quit()
            else:
                self._dead_ticks = 0
        # 定时重新置顶（防止被其他置顶窗口压住）
        self._keep_top()

    def _tick_logs(self):
        path = str((self.state or {}).get("log_path") or "")
        if not path or not os.path.exists(path):
            path = self._today_log_path()
        kind, new = self._log_tail.poll(path)
        if kind == "reload":
            self._render_log_all()
        elif kind == "append" and new:
            for ts, msg, lvl in new:
                self._log_line(msg, lvl, ts=ts)

    def _tick_state(self, force=False):
        st = ipc.read_state()
        if not st:
            st = {}
        self.state = st
        # 主程序存活判断（state.pid）
        if st.get("pid") and not self.owner_pid:
            self.owner_pid = int(st["pid"])

        # 标题
        try:
            self.title_lbl.configure(text=f"POC 日志浮窗 · v{st.get('version', ipc.APP_VERSION)}")
        except Exception:
            pass

        # 今日统计
        td = st.get("today") or {}
        sn = int(td.get("success_n") or 0)
        fn = int(td.get("fail_n") or 0)
        kn = int(td.get("skip_n") or 0)
        sp = td.get("success_pcs") or 0
        fp = td.get("fail_pcs") or 0
        kp = td.get("skip_pcs") or 0
        total = sn + fn + kn
        rate = f"{(100.0 * sn / total):.1f}%" if total else "—"
        try:
            self.today_head.configure(text=f"今日统计 · {td.get('date') or datetime.now().strftime('%Y-%m-%d')}")
            self.today_n_lbl.configure(
                text=f"成功 {sn} · 失败 {fn} · 跳过 {kn}",
                fg=TEXT)
            self.today_p_lbl.configure(
                text=f"件数 {_fmt_pcs(sp)} / {_fmt_pcs(fp)} / {_fmt_pcs(kp)} · 成功率 {rate}")
        except Exception:
            pass

        # POC 连接
        poc = st.get("poc") or {}
        lvl = str(poc.get("level") or "")
        ptext = str(poc.get("text") or "POC 未连接")
        pcol = _light(lvl) if lvl else DIS
        try:
            self.poc_dot.configure(fg=pcol)
            self.poc_lbl.configure(text=ptext, fg=(TEXT if lvl in ("ok", "bad") else "#B6C0D2"))
            self.strip_dot.configure(fg=pcol)
        except Exception:
            pass
        self._poc_ok = (lvl == "ok")

        # 仓库/方向/日期
        ctx = st.get("ctx") or {}
        try:
            self.ctx_lbl.configure(
                text=f"仓库：{ctx.get('warehouse') or '—'}\n"
                     f"方向：{ctx.get('direction') or '—'}\n"
                     f"业务日期：{ctx.get('biz_date') or '—'}")
        except Exception:
            pass

        # 三灯
        lamps = st.get("lamps") or {}
        for key, wdg in (("watchdog", self.lamp_wd), ("dedupe", self.lamp_dd), ("datasource", self.lamp_ds)):
            lm = lamps.get(key) or {}
            try:
                wdg["dot"].configure(fg=_light(lm.get("level")))
                wdg["lbl"].configure(text=f"{wdg['name']} {lm.get('text') or '—'}")
            except Exception:
                pass

        # 操作速度（用户刚拖过 3 秒内不回写，防打架）
        try:
            if time.time() > self._speed_dirty_until and st.get("speed") is not None:
                spd = float(st.get("speed"))
                spd = max(ipc.SPEED_MIN, min(ipc.SPEED_MAX, spd))
                if abs(float(self._speed_var.get()) - spd) > 0.011:
                    self._speed_var.set(spd)
                self.speed_val_lbl.configure(text=f"{spd:.2f}s")
        except Exception:
            pass

        # 当前动作 + 状态
        state = str(st.get("state") or "idle")
        action = str(st.get("action") or "").strip()
        icol = {"idle": "#B6C0D2", "running": TEXT, "paused": WARN, "step": WARN,
                "stop_pending": BAD, "stopping": BAD, "after_current_pending": WARN,
                "after_current_done": WARN, "stopped": BAD}.get(state, TEXT)
        if not action:
            action = "空闲 · 等待开始" if state in ("idle", "") else state
        try:
            self.action_lbl.configure(text=action, fg=icol)
        except Exception:
            pass
        short = action if len(action) <= 26 else action[:25] + "…"
        try:
            self.strip_lbl.configure(text=short)
        except Exception:
            pass

        # 启动控制区（开始/预演/暂停/继续 → 按 phase 置灰）
        try:
            self._tick_start_controls()
        except Exception:
            pass
        # 主程序给浮窗的即时提示（如"已有任务在运行，已忽略重复开始"）写进日志区
        try:
            nt = st.get("notice")
            if isinstance(nt, dict) and nt.get("text"):
                ts_n = float(nt.get("ts") or 0)
                if ts_n and ts_n != getattr(self, "_last_notice_ts", 0.0):
                    self._last_notice_ts = ts_n
                    if ts_n > time.time() - 30:
                        self._log_line(f"⚠ {nt.get('text')}", "warn")
        except Exception:
            pass

        # 底部信息
        try:
            ver = st.get("version") or ipc.APP_VERSION
            cache_mb = st.get("cache_mb")
            el = _fmt_hms(st.get("elapsed_sec"))
            pid = st.get("pid") or "—"
            ts = st.get("ts")
            fresh = bool(ts and (time.time() - float(ts)) < 4.0)
            st_txt = ("主程序运行中" if fresh else "主程序未响应/未启动")
            foot = f"v{ver} · PID {pid} · {st_txt} · 耗时 {el}"
            if cache_mb is not None:
                foot += f" · 缓存 {float(cache_mb):.1f}MB"
            self.foot_lbl.configure(text=foot)
        except Exception:
            pass

    # ---------------- 退出 ----------------
    def _quit(self):
        if self._closing:
            return
        self._closing = True
        try:
            self._save_pos()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass
        try:
            os._exit(0)
        except Exception:
            pass


def main():
    owner_pid = 0
    manual = False
    for i, a in enumerate(sys.argv[1:]):
        if a == "--pid" and i + 2 <= len(sys.argv) - 1:
            try:
                owner_pid = int(sys.argv[i + 2])
            except Exception:
                owner_pid = 0
        if a == "--manual":
            manual = True
    ipc.ensure_dir()
    root = tk.Tk()
    try:
        root.title("POC 出入库助手 · 日志浮窗")
    except Exception:
        pass
    app = FloatWindow(root, owner_pid=owner_pid, manual=manual)
    try:
        root.mainloop()
    except Exception:
        pass
    try:
        os._exit(0)
    except Exception:
        pass


if __name__ == "__main__":
    main()