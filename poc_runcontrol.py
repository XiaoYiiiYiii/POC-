# -*- coding: utf-8 -*-
"""POC 出入库助手 · 运行控制（系统级全局热键 + 可恢复暂停 + 急停 + 单步）。

设计要点：
- 暂停 / 急停 / 单步全部通过「标志位 + 检查点」实现，绝不用强杀线程。
  录入线程在每个动作前后、每次等待轮询里调用 checkpoint()，命中即停 / 即抛。
- StopTaskError 继承 BaseException：可穿透所有 `except Exception`，一路冒泡到
  助手顶层收尾逻辑，不会被录入引擎的重试 / 失败处理吞掉。
- 看门狗「无进展」计时在暂停 / 急停期间冻结（freeze_clock），恢复后重新计时，
  避免暂停时被看门狗误判 POC 死机。
- 全局热键用 win32 RegisterHotKey + GetMessage 后台线程实现，POC / 助手窗口
  聚焦时均生效（实际为系统级，任何窗口聚焦都生效）。
"""

import ctypes
import threading
import time
from ctypes import wintypes

try:
    import poc_float_ipc as _ipc
except Exception:      # 独立自测时允许没有 ipc 模块
    _ipc = None


class StopTaskError(BaseException):
    """用户急停（Esc / 浮窗急停）：终止本次任务并保留断点（已完成条目、当前条目、POC 会话状态）。"""

    def __init__(self, reason="用户急停（Esc）"):
        super().__init__(reason)
        self.reason = reason
        self.via = "hotkey"


# ---- Windows 热键：修饰键与虚拟键码 ----
_MOD_NOREPEAT = 0x4000
_MOD_MAP = {"ctrl": 0x0002, "alt": 0x0001, "shift": 0x0004, "win": 0x0008,
            "control": 0x0002, "menu": 0x0001}

_VK_MAP = {}
for _i in range(0x30, 0x3A):          # 0-9
    _VK_MAP[chr(_i)] = _i
for _i in range(0x41, 0x5B):          # A-Z
    _VK_MAP[chr(_i)] = _i
_VK_MAP.update({
    "F1": 0x70, "F2": 0x71, "F3": 0x72, "F4": 0x73, "F5": 0x74, "F6": 0x75,
    "F7": 0x76, "F8": 0x77, "F9": 0x78, "F10": 0x79, "F11": 0x7A, "F12": 0x7B,
    "ESCAPE": 0x1B, "ESC": 0x1B, "SPACE": 0x20, "TAB": 0x09,
    "ENTER": 0x0D, "RETURN": 0x0D, "PAUSE": 0x13, "SCROLLLOCK": 0x91,
    "INSERT": 0x2D, "DELETE": 0x2E, "HOME": 0x24, "END": 0x23,
    "PAGEUP": 0x21, "PAGEDOWN": 0x22, "UP": 0x26, "DOWN": 0x28,
    "LEFT": 0x25, "RIGHT": 0x27,
})

DEFAULT_KEYS = {"pause": "F9", "step": "F10", "stop": "Escape"}


def parse_key(spec):
    """把键位描述解析成 (virtual_key, modifiers)。支持 'F9'、'Escape'、'Ctrl+Alt+F9' 等。"""
    spec = (spec or "").strip()
    if not spec:
        raise ValueError("空键位")
    tokens = [p.strip().lower()
              for p in spec.replace("+", " ").replace("-", " ").replace("_", " ").split()
              if p.strip()]
    mods = 0
    vk = 0
    for p in tokens:
        if p in _MOD_MAP:
            mods |= _MOD_MAP[p]
        else:
            key = p.upper()
            if key in _VK_MAP:
                vk = _VK_MAP[key]
            elif len(p) == 1 and p.isalnum():
                vk = ord(p.upper())
            else:
                raise ValueError("未知键位: %s" % p)
    if not vk:
        raise ValueError("未解析到按键: %s" % spec)
    return vk, mods


def _now_str():
    return time.strftime("%H:%M:%S")


class RunControl:
    """运行控制中心：注册全局热键，提供检查点供录入线程暂停 / 急停 / 单步。"""

    def __init__(self, log=None, ui=None, state_cb=None, keys=None):
        self.log = log or (lambda *_a, **_k: None)
        self.ui = ui or (lambda fn: fn())       # 把 fn marshal 到主线程执行（root.after）
        self.state_cb = state_cb                # state_cb(state, reason, snapshot)，在主线程回调
        self._lock = threading.RLock()
        self._keys = dict(keys or DEFAULT_KEYS)
        self._active = False
        self._running = False
        self._pause_requested = False
        self._stop_requested = False
        self._step_requested = False
        self._paused = False
        self._pause_reason = ""
        self._next_action = ""
        self._state = "idle"
        self._resume = threading.Event()
        self._resume.set()
        self._watchdog = None
        self._hotkey_thread = None
        self._hotkey_stop = threading.Event()
        self._key_lock = threading.Lock()
        self._last_key_time = {}
        # 急停热键连按两次确认：首次按下的时间戳（0=未待确认）
        self._stop_arm_at = 0.0
        # 浮窗 stop.flag：abort（急停）/ after_current（本单录完后停止）
        self._ipc = _ipc
        self._flag_sig = None
        self._stop_reason = "用户急停（Esc）"
        self._stop_via = "hotkey"
        self._after_current = False
        self._after_current_reason = ""

    # ---------- 看门狗挂接 ----------
    def bind_watchdog(self, wd):
        self._watchdog = wd

    # ---------- 会话生命周期 ----------
    def begin_session(self):
        with self._lock:
            self._active = True
            self._running = True
            self._pause_requested = False
            self._stop_requested = False
            self._step_requested = False
            self._paused = False
            self._pause_reason = ""
            self._next_action = ""
            self._state = "running"
            self._stop_reason = "用户急停（Esc）"
            self._stop_via = "hotkey"
            self._after_current = False
            self._after_current_reason = ""
            self._flag_sig = None
        self._clear_flag()
        self._resume.set()
        self._start_hotkeys()
        self._log_ts("开始本次任务（热键：%s）" % self.describe())
        self._notify("running", "开始")

    def end_session(self):
        self._stop_hotkeys()
        with self._lock:
            self._active = False
            self._running = False
            self._pause_requested = False
            self._stop_requested = False
            self._step_requested = False
            self._paused = False
            self._state = "idle"
            self._after_current = False
            self._after_current_reason = ""
            self._flag_sig = None
        self._clear_flag()
        self._resume.set()
        self._unfreeze()
        self._log_ts("结束本次任务")
        self._notify("idle", "结束")

    def is_active(self):
        return self._active

    def describe(self):
        k = dict(self._keys)
        return "暂停=%s，急停=%s，单步=%s" % (
            k.get("pause", "F9"), k.get("stop", "Escape"), k.get("step", "F10"))

    def update_keys(self, keys):
        """运行时更新热键键位；若正在运行则重挂热键监听。"""
        with self._lock:
            self._keys = dict(keys or DEFAULT_KEYS)
        if self._active:
            self._stop_hotkeys()
            self._start_hotkeys()

    # ---------- 热键（后台线程 RegisterHotKey + GetMessage） ----------
    def _start_hotkeys(self):
        if self._hotkey_thread is not None and self._hotkey_thread.is_alive():
            return
        self._hotkey_stop.clear()
        self._hotkey_thread = threading.Thread(
            target=self._hotkey_loop, daemon=True, name="poc-hotkeys")
        self._hotkey_thread.start()

    def _stop_hotkeys(self):
        self._hotkey_stop.set()
        th = self._hotkey_thread
        if th is not None:
            tid = getattr(th, "ident", 0)
            if tid:
                try:
                    # WM_QUIT 唤醒 GetMessage 阻塞，让线程自然退出
                    ctypes.windll.user32.PostThreadMessageW(tid, 0x0012, 0, 0)
                except Exception:
                    pass

    def _hotkey_loop(self):
        try:
            user32 = ctypes.windll.user32
        except Exception as e:
            self._log_ts("[热键] 无法加载 user32：%s" % e)
            return
        parsed = {}
        for name, key in self._keys.items():
            try:
                parsed[name] = parse_key(key)
            except Exception as e:
                self._log_ts("[热键] 键位 %s=%s 解析失败：%s" % (name, key, e))
        hids = {}
        hid = 1
        for name, (vk, mods) in parsed.items():
            try:
                ok = user32.RegisterHotKey(None, hid, mods | _MOD_NOREPEAT, vk)
                if ok:
                    hids[hid] = name
                else:
                    self._log_ts("[热键] 注册失败（可能被其他程序占用）: %s=%s" % (name, self._keys[name]))
            except Exception as e:
                self._log_ts("[热键] 注册异常 %s：%s" % (name, e))
            hid += 1
        msg = wintypes.MSG()
        while not self._hotkey_stop.is_set():
            try:
                r = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
            except Exception:
                break
            if r in (0, -1):
                break
            if int(msg.message) == 0x0312:  # WM_HOTKEY
                name = hids.get(int(msg.wParam))
                if name:
                    self._on_key(name)
        for h in list(hids):
            try:
                user32.UnregisterHotKey(None, h)
            except Exception:
                pass

    def _on_key(self, name):
        return self.trigger(name, via="hotkey")

    def trigger(self, name, via="hotkey"):
        """热键与界面按钮的统一入口：'pause' | 'step' | 'stop'。

        via='hotkey' 时急停需连按两次（2 秒内）才生效，防止误触单次 Esc；
        界面上的急停按钮（via='button'）单击立即生效。
        其余动作：同一动作两次有效触发至少间隔 0.5 秒（防误触）。
        返回 True 表示本次触发被接受。
        """
        if name not in ("pause", "step", "stop"):
            return False
        now = time.time()
        if name == "stop" and via == "hotkey":
            if not self._active:
                return False
            key_label = str(self._keys.get("stop", "Escape") or "Escape")
            if key_label.lower() == "escape":
                key_label = "Esc"
            with self._key_lock:
                armed = self._stop_arm_at
                # 首次按下：待确认；2 秒内再次按下：确认急停
                if armed and 0.12 <= now - armed <= 2.0:
                    self._stop_arm_at = 0.0
                    confirm = True
                else:
                    self._stop_arm_at = now
                    confirm = False
            if not confirm:
                self._log_ts("[热键] 已按 %s（1/2）：2 秒内再按一次 %s 才会急停" % (key_label, key_label))
                return True
            self._log_ts("[热键] 连按两次 %s 确认急停" % key_label)
            self._on_stop_key()
            return True
        with self._key_lock:
            last = self._last_key_time.get(name, 0.0)
            if now - last < 0.5:
                return False
            self._last_key_time[name] = now
            if name == "stop":
                self._stop_arm_at = 0.0
        if name == "pause":
            self._on_pause_key()
        elif name == "stop":
            self._on_stop_key()
        elif name == "step":
            self._on_step_key()
        return True

    def _on_pause_key(self):
        with self._lock:
            if not self._active:
                return
            if self._paused or self._pause_requested:
                # 暂停 / 已请求暂停 → 继续
                self._pause_requested = False
                self._step_requested = False
                self._paused = False
                self._state = "after_current_pending" if self._after_current else "running"
                self._resume.set()
                self._log_ts("继续（F9）")
                self._notify("running", "继续")
            else:
                self._pause_requested = True
                self._resume.clear()
                self._log_ts("暂停请求（F9）：将在下一个检查点生效")
                self._notify("pause_pending", "暂停请求")

    def _on_stop_key(self):
        self.request_stop("abort", reason="用户急停（Esc）", via="hotkey")

    def _on_step_key(self):
        with self._lock:
            if not self._active:
                return
            self._step_requested = True
            self._pause_requested = False
            if self._paused:
                self._paused = False
                self._resume.set()
        self._log_ts("单步（F10）：执行下一步动作后暂停")
        self._notify("step", "单步")

    # ---------- 外部请求：暂停 / 继续（浮窗 command.json；不依赖热键防误触） ----------
    def request_pause(self, reason="浮窗暂停"):
        """显式请求暂停（不管当前是否已暂停）；下一个检查点生效，看门狗计时冻结。返回 True=已接受。"""
        with self._lock:
            if not self._active:
                return False
            if self._paused or self._pause_requested:
                return True
            self._pause_requested = True
            self._step_requested = False
            if self._state in ("running", "after_current_pending", "after_current_done"):
                self._state = "pause_pending"
            self._resume.clear()
        self._log_ts("暂停请求（%s）：将在下一个检查点生效（看门狗计时冻结）" % reason)
        self._notify("pause_pending", "暂停请求")
        return True

    def request_resume(self, reason="浮窗继续"):
        """显式请求继续（已暂停/暂停请求中有效）。返回 True=已接受。"""
        with self._lock:
            if not self._active:
                return False
            if not (self._paused or self._pause_requested):
                return False
            self._pause_requested = False
            self._step_requested = False
            self._paused = False
            self._state = "after_current_pending" if self._after_current else "running"
            self._resume.set()
        self._log_ts("继续（%s）" % reason)
        self._notify("running", "继续")
        return True

    # ---------- 外部请求（浮窗 stop.flag / 浮窗按钮） ----------
    def request_stop(self, mode="abort", reason="", via="float"):
        """请求停止本次任务。返回 True=已被接受（有活动任务）；False=当前没有运行中的任务。

        mode='abort'        立即急停：下一个检查点抛 StopTaskError（保留断点，等同 Esc）
        mode='after_current' 本单录完后停止：不打断当前单据，录完保存后在下一张开单前停
        """
        m = str(mode or "abort").lower()
        prefix = "用户急停（Esc）" if via == "hotkey" else (reason or "浮窗请求")
        with self._lock:
            if not self._active:
                return False
            if m in ("after_current", "aftercurrent", "after"):
                already = self._after_current
                if not already:
                    self._after_current = True
                    self._after_current_reason = prefix
                    self._state = "after_current_pending"
                self._pause_requested = False
                self._step_requested = False
                if self._paused:
                    self._paused = False
                    self._resume.set()
            else:
                already = self._stop_requested
                self._stop_requested = True
                self._stop_reason = prefix
                self._stop_via = via
                self._pause_requested = False
                self._step_requested = False
                self._paused = False
                self._state = "stopping"
                self._resume.set()
        if already:
            return True      # 同一请求可能同时被桥接线程与录入线程检查点读到，只记一次日志
        if m in ("after_current", "aftercurrent", "after"):
            self._log_ts("『本单录完后停止』请求（%s）：当前单据录完后停止，不打断正在录入的单据" % prefix)
            self._notify("after_current_pending", "本单录完后停止")
        else:
            extra = "（浮窗 stop.flag）" if via != "hotkey" else ""
            self._log_ts("急停请求%s：%s；将在下一个检查点终止任务（保留断点）" % (extra, prefix))
            self._notify("stop_pending", "急停请求")
        return True

    def after_current_requested(self):
        with self._lock:
            return bool(self._after_current)

    def consume_after_current(self):
        """『本单录完后停止』生效：当前单据已录完。删除 stop.flag 并返回 True；未请求返回 False。"""
        with self._lock:
            if not self._after_current:
                return False
            self._after_current = False
            self._after_current_reason = ""
            if self._state == "after_current_pending":
                self._state = "after_current_done"
        self._clear_flag()
        self._log_ts("『本单录完后停止』生效：当前单据已录完，停止后续开单（断点已保留）")
        self._notify("after_current_done", "本单录完后停止")
        return True

    # ---------- stop.flag（浮窗写，主程序读） ----------
    def _clear_flag(self):
        ipc = self._ipc
        if ipc is None:
            return
        try:
            ipc.clear_stop_flag()
        except Exception:
            pass

    def _poll_stop_flag(self):
        """在检查点里直接读 stop.flag / command.json：不依赖主界面消息循环，界面卡死也能在 1 秒内停。"""
        ipc = self._ipc
        if ipc is None or not self._active:
            return
        # command.json 统一通道兜底：急停 / 本单录完后停止 直接在此读取（桥接线程同时也在轮询）
        try:
            cmd = ipc.read_command()
        except Exception:
            cmd = None
        if isinstance(cmd, dict):
            act = str(cmd.get("action") or "").strip().lower()
            if act in ("abort", "stop_after_current"):
                csig = (("cmd:abort" if act == "abort" else "cmd:after_current"), str(cmd.get("ts") or ""))
                if csig != self._flag_sig:
                    self._flag_sig = csig
                    if act == "stop_after_current":
                        if not self.after_current_requested():
                            self.request_stop("after_current", reason="浮窗：本单录完后停止",
                                              via="float_command")
                    elif not self._stop_requested:
                        self.request_stop("abort", reason="浮窗急停（command.json）", via="float_command")
        flag = None
        try:
            flag = ipc.read_stop_flag()
        except Exception:
            flag = None
        if not flag:
            return
        sig = (str(flag.get("mode") or "abort"), str(flag.get("ts") or ""))
        if sig == self._flag_sig:
            return
        self._flag_sig = sig
        mode = str(flag.get("mode") or "abort").lower()
        if mode in ("after_current", "aftercurrent", "after"):
            if not self.after_current_requested():
                self.request_stop("after_current", reason="浮窗：本单录完后停止", via="float_flag")
            return
        if not self._stop_requested:
            self.request_stop("abort", reason="浮窗急停（stop.flag）", via="float_flag")

    # ---------- 检查点（录入线程调用） ----------
    def set_next_action(self, label):
        with self._lock:
            self._next_action = str(label or "")

    def snapshot(self):
        with self._lock:
            return {
                "state": self._state,
                "paused": self._paused,
                "pause_reason": self._pause_reason,
                "next_action": self._next_action,
                "after_current": bool(self._after_current),
                "keys": dict(self._keys),
            }

    def checkpoint(self, next_action=""):
        """每个动作前后、每次等待轮询里调用。

        - stop.flag（浮窗）：每次检查点直接读文件 → 立即急停 / 本单录完后停止
        - 急停：抛 StopTaskError（保留断点），并删除 stop.flag
        - 单步 / 暂停：设置 paused 后阻塞等待继续 / 急停
        """
        if not self._active:
            return
        self._poll_stop_flag()
        if next_action:
            with self._lock:
                self._next_action = next_action
        hit_stop = False
        stop_reason = ""
        stop_via = "hotkey"
        with self._lock:
            if self._stop_requested:
                hit_stop = True
                stop_reason = self._stop_reason or "用户急停（Esc）"
                stop_via = self._stop_via
                self._stop_requested = False
                self._pause_requested = False
                self._step_requested = False
                self._paused = False
                self._state = "stopped"
                self._resume.set()
            elif self._step_requested:
                self._step_requested = False
                if not self._paused:
                    self._paused = True
                    self._state = "paused"
                    self._pause_reason = "单步暂停"
                    self._resume.clear()
            elif self._pause_requested:
                self._pause_requested = False
                if not self._paused:
                    self._paused = True
                    self._state = "paused"
                    self._pause_reason = "暂停"
                    self._resume.clear()
        if hit_stop:
            self._clear_flag()
            self._unfreeze()
            self._log_ts("急停生效：%s（断点已保留，stop.flag 已清除）" % stop_reason)
            err = StopTaskError(stop_reason)
            err.via = stop_via
            raise err
        if self._paused:
            self._wait_paused()

    def _wait_paused(self):
        reason = self._pause_reason or "暂停"
        self._freeze()
        self._notify("paused", reason)
        self._log_ts("%s生效：当前步骤 / 下一步 = %s" % (reason, self._next_action or "—"))
        while True:
            # 暂停等待期间同样轮询 stop.flag：暂停中浮窗点急停也要立刻生效
            self._poll_stop_flag()
            with self._lock:
                if self._stop_requested:
                    stop_reason = self._stop_reason or "用户急停（Esc）"
                    stop_via = self._stop_via
                    self._stop_requested = False
                    self._pause_requested = False
                    self._step_requested = False
                    self._paused = False
                    self._state = "stopped"
                    self._resume.set()
                    self._unfreeze()
                    self._clear_flag()
                    self._log_ts("急停生效：%s（断点已保留，stop.flag 已清除）" % stop_reason)
                    err = StopTaskError(stop_reason)
                    err.via = stop_via
                    raise err
                if not self._paused:
                    break
            self._resume.wait(0.1)
        self._unfreeze()
        self._notify("running", "继续")
        self._log_ts("继续执行")

    # ---------- 看门狗计时冻结 ----------
    def _freeze(self):
        wd = self._watchdog
        if wd is not None:
            try:
                wd.freeze_clock()
            except Exception:
                pass

    def _unfreeze(self):
        wd = self._watchdog
        if wd is not None:
            try:
                wd.unfreeze_clock()
            except Exception:
                pass

    # ---------- 通知 / 日志 ----------
    def _notify(self, state, reason):
        cb = self.state_cb
        if cb is None:
            return
        snap = self.snapshot()

        def _run():
            try:
                cb(state, reason, snap)
            except Exception:
                pass
        try:
            self.ui(_run)
        except Exception:
            pass

    def _log_ts(self, msg):
        # 助手 _log 已带日期时间戳，这里统一加模块前缀即可
        try:
            self.log("[运行控制] %s" % msg)
        except Exception:
            pass
