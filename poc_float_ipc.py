# -*- coding: utf-8 -*-
"""POC 出入库助手 · 日志控制浮窗 IPC（主程序与独立浮窗进程之间只通过文件通信）。

目录：<仓库>/_poc_data/float/   （已在 .gitignore 忽略）
  state.json          主程序原子写：状态、当前动作、进度、今日统计、POC 连接、仓库/方向/日期、
                      看门狗/查重/数据源状态灯、操作速度、缓存占用、耗时、版本、日志路径、主程序 PID
  stop.flag           浮窗写：{"mode":"abort"|"after_current","ts":...,"src":"float"}
                      主程序在录入线程的检查点 / 等待轮询里直接读取（不经过主界面消息循环，界面卡死也能停），
                      停止生效后由主程序删除。
  cmd/cmd_*.json      浮窗写的命令队列（重连 POC / 校准窗口 / 清理日志 / 退出助手 / 设速度 / 日志留痕 …），
                      主程序后台线程消费处理后删除。
  daily_stats.json    主程序维护的今日累计统计（成功/失败/跳过 单数 + 件数）。
  float_actions.log   浮窗侧按钮动作留痕（主程序冻结时也能追溯）。

本模块只用标准库；主程序与浮窗进程都能 import。
"""
from __future__ import annotations

import ctypes
import json
import os
import random
import time
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
FLOAT_ROOT = os.path.join(HERE, "_poc_data", "float")
STATE_FILE = os.path.join(FLOAT_ROOT, "state.json")
STOP_FLAG = os.path.join(FLOAT_ROOT, "stop.flag")
COMMAND_FILE = os.path.join(FLOAT_ROOT, "command.json")
CMD_DIR = os.path.join(FLOAT_ROOT, "cmd")
DAILY_STATS_FILE = os.path.join(FLOAT_ROOT, "daily_stats.json")
ACTIONS_LOG = os.path.join(FLOAT_ROOT, "float_actions.log")

APP_NAME = "POC 出入库助手"
APP_VERSION = "2026.12.29"
SPEED_MIN = 0.1
SPEED_MAX = 3.0

# 浮窗 → 主程序的统一控制命令（command.json 的 action 字段）
COMMAND_ACTIONS = ("start", "start_rehearsal", "pause", "resume", "abort", "stop_after_current")


def ensure_dir(path: str = FLOAT_ROOT) -> str:
    try:
        os.makedirs(path, exist_ok=True)
    except Exception:
        pass
    return path


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _atomic_write_json(path: str, obj) -> bool:
    try:
        d = os.path.dirname(os.path.abspath(path))
        if d:
            os.makedirs(d, exist_ok=True)
        tmp = f"{path}.{os.getpid()}.{random.randint(1000, 9999)}.tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(obj, f, ensure_ascii=False, indent=2)
            f.flush()
            try:
                os.fsync(f.fileno())
            except Exception:
                pass
        os.replace(tmp, path)
        return True
    except Exception:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except Exception:
            pass
        return False


def read_json(path: str, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


# ---------------------------------------------------------------- state.json
def write_state(state: dict) -> bool:
    ensure_dir()
    st = dict(state or {})
    st["ts"] = time.time()
    st["updated"] = now_str()
    st.setdefault("app", APP_NAME)
    st.setdefault("version", APP_VERSION)
    return _atomic_write_json(STATE_FILE, st)


def read_state() -> dict:
    d = read_json(STATE_FILE, {})
    return d if isinstance(d, dict) else {}


# ---------------------------------------------------------------- stop.flag
def write_stop_flag(mode: str = "abort", src: str = "float", extra: str = "") -> bool:
    """浮窗 → 主程序：急停 / 本单录完后停止。mode: abort | after_current"""
    m = "after_current" if str(mode).lower() in ("after_current", "after", "aftercurrent") else "abort"
    ensure_dir()
    return _atomic_write_json(STOP_FLAG, {"mode": m, "src": src, "ts": time.time(),
                                           "time": now_str(), "extra": str(extra or "")})


def read_stop_flag():
    """返回 {"mode","ts",...} 或 None（标志不存在/无法解析）。"""
    try:
        if not os.path.exists(STOP_FLAG):
            return None
        with open(STOP_FLAG, "r", encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, dict):
            d.setdefault("mode", "abort")
            return d
        return {"mode": "abort"}
    except Exception:
        return None


def clear_stop_flag() -> bool:
    try:
        if os.path.exists(STOP_FLAG):
            os.remove(STOP_FLAG)
        return True
    except Exception:
        return False


# ---------------------------------------------------------------- command.json（统一命令通道）
def write_command(action: str, src: str = "float", **extra) -> bool:
    """浮窗 → 主程序：统一控制命令。
    action: start / start_rehearsal / pause / resume / abort / stop_after_current（带 ts 时间戳）。
    主程序在空闲等待与每个动作间隙轮询读取（桥接线程 0.2s + 运行检查点兜底），1 秒内响应；
    执行后由主程序删除该文件。"""
    act = str(action or "").strip().lower()
    if act not in COMMAND_ACTIONS:
        return False
    ensure_dir()
    payload = {"action": act, "src": src, "ts": time.time(), "time": now_str(),
               "pid": os.getpid()}
    payload.update(extra or {})
    return _atomic_write_json(COMMAND_FILE, payload)


def read_command():
    """返回 {"action","ts","time",...} 或 None（不存在/损坏）。"""
    try:
        if not os.path.exists(COMMAND_FILE):
            return None
        with open(COMMAND_FILE, "r", encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, dict) and str(d.get("action") or ""):
            return d
        # 内容异常：超过 3 秒仍无法解析就删掉，避免卡住
        if time.time() - os.path.getmtime(COMMAND_FILE) > 3:
            clear_command()
    except Exception:
        try:
            if time.time() - os.path.getmtime(COMMAND_FILE) > 3:
                clear_command()
        except Exception:
            pass
    return None


def clear_command() -> bool:
    try:
        if os.path.exists(COMMAND_FILE):
            os.remove(COMMAND_FILE)
        return True
    except Exception:
        return False


# ---------------------------------------------------------------- cmd 队列
def _cmd_seq() -> int:
    try:
        return int(time.time() * 1000) % 100000000
    except Exception:
        return 0


def send_cmd(cmd: str, **params) -> str:
    """浮窗 → 主程序：写一个命令文件，返回路径（失败返回空串）。"""
    d = ensure_dir(CMD_DIR)
    ensure_dir()
    name = f"cmd_{time.time():.6f}_{os.getpid()}_{random.randint(100, 999)}.json"
    path = os.path.join(d, name)
    payload = {"cmd": str(cmd or ""), "ts": time.time(), "time": now_str()}
    payload.update(params or {})
    if _atomic_write_json(path, payload):
        return path
    return ""


def list_cmds():
    """按文件名（即时间）升序返回 [(path, payload), ...]。"""
    out = []
    try:
        if not os.path.isdir(CMD_DIR):
            return out
        for n in sorted(os.listdir(CMD_DIR)):
            if not n.startswith("cmd_") or not n.endswith(".json"):
                continue
            p = os.path.join(CMD_DIR, n)
            d = read_json(p, None)
            if isinstance(d, dict):
                out.append((p, d))
            else:
                # 写了一半/损坏的命令文件：跳过并清掉，避免卡住队列
                try:
                    if time.time() - os.path.getmtime(p) > 3:
                        os.remove(p)
                except Exception:
                    pass
    except Exception:
        pass
    return out


def remove_cmd(path: str) -> bool:
    try:
        os.remove(path)
        return True
    except Exception:
        return False


# ---------------------------------------------------------------- 每日统计
def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def load_daily_stats() -> dict:
    d = read_json(DAILY_STATS_FILE, None)
    today = today_str()
    if not isinstance(d, dict) or d.get("date") != today:
        d = {"date": today, "success_n": 0, "success_pcs": 0.0,
             "fail_n": 0, "fail_pcs": 0.0, "skip_n": 0, "skip_pcs": 0.0}
    for k in ("success_n", "fail_n", "skip_n"):
        try:
            d[k] = int(d.get(k) or 0)
        except Exception:
            d[k] = 0
    for k in ("success_pcs", "fail_pcs", "skip_pcs"):
        try:
            d[k] = float(d.get(k) or 0.0)
        except Exception:
            d[k] = 0.0
    return d


def save_daily_stats(d: dict) -> bool:
    ensure_dir()
    return _atomic_write_json(DAILY_STATS_FILE, dict(d or {}))


# ---------------------------------------------------------------- 进程存活
def pid_alive(pid: int) -> bool:
    """Windows：OpenProcess + GetExitCodeProcess 判断 PID 是否仍存活。"""
    try:
        pid = int(pid or 0)
    except Exception:
        return False
    if pid <= 0:
        return False
    try:
        k32 = ctypes.windll.kernel32
        k32.OpenProcess.restype = ctypes.c_void_p
        k32.OpenProcess.argtypes = [ctypes.c_uint, ctypes.c_int, ctypes.c_uint]
        k32.GetExitCodeProcess.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_ulong)]
        k32.CloseHandle.argtypes = [ctypes.c_void_p]
        hp = k32.OpenProcess(0x1000, False, int(pid))  # PROCESS_QUERY_LIMITED_INFORMATION
        if not hp:
            return False
        try:
            code = ctypes.c_ulong(0)
            if k32.GetExitCodeProcess(hp, ctypes.byref(code)) and code.value != 259:  # STILL_ACTIVE
                return False
        finally:
            k32.CloseHandle(hp)
        return True
    except Exception:
        return False


def append_action_log(text: str) -> None:
    """浮窗侧动作留痕（主程序冻结时也能追溯）。"""
    try:
        ensure_dir()
        with open(ACTIONS_LOG, "a", encoding="utf-8") as f:
            f.write(f"[{now_str()}] {text}\n")
    except Exception:
        pass


# ---------------------------------------------------------------- 主程序桥接
class FloatBridge:
    """主程序侧后台线程：
    - 每 0.2s 检查 stop.flag → 回调 on_stop_flag(mode, flag)（不依赖主界面消息循环）
    - 每 0.2s 消费 cmd/ 队列 → handlers[cmd](params) → 写主日志
    - 每 0.25s（有变化时）/ 1s（心跳）把 state_provider() 的字典原子写入 state.json
    """

    def __init__(self, log=None, state_provider=None, on_stop_flag=None, handlers=None,
                 on_command=None):
        self.log_cb = log or (lambda *_a, **_k: None)
        self.state_provider = state_provider
        self.on_stop_flag = on_stop_flag
        self.on_command = on_command
        self.handlers = dict(handlers or {})
        self._stop = None
        self._thread = None
        self._last_write = 0.0
        self._last_sig = ""
        self._last_flag_sig = None
        self._flag_handled_sig = None
        self._last_cmd_sig = None

    # ---- 生命周期 ----
    def start(self):
        import threading
        if self._thread is not None and self._thread.is_alive():
            return
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._loop, daemon=True, name="poc-float-bridge")
        self._thread.start()

    def stop(self):
        try:
            if self._stop is not None:
                self._stop.set()
        except Exception:
            pass
        th = self._thread
        if th is not None:
            try:
                th.join(timeout=1.5)
            except Exception:
                pass

    def log(self, msg: str):
        try:
            self.log_cb(msg)
        except Exception:
            pass

    # ---- 主循环 ----
    def _loop(self):
        while self._stop is not None and not self._stop.is_set():
            try:
                self._poll_stop()
            except Exception:
                pass
            try:
                self._poll_command()
            except Exception:
                pass
            try:
                self._poll_cmds()
            except Exception:
                pass
            try:
                self._publish_state()
            except Exception:
                pass
            try:
                self._stop.wait(0.2)
            except Exception:
                time.sleep(0.2)

    # ---- stop.flag ----
    def _poll_stop(self):
        flag = read_stop_flag()
        if not flag:
            self._last_flag_sig = None
            return
        sig = (str(flag.get("mode") or "abort"), str(flag.get("ts") or ""))
        if sig == self._last_flag_sig:
            return
        self._last_flag_sig = sig
        mode = str(flag.get("mode") or "abort").lower()
        cb = self.on_stop_flag
        if cb is None:
            return
        try:
            handled = cb(mode, flag)
        except Exception as e:
            self.log(f"[浮窗] 处理 stop.flag 失败：{type(e).__name__}: {e}")
            return
        # handled=False 表示主程序当前没有活动会话（回调里已写日志）：标志已失效，直接清掉
        if handled is False:
            clear_stop_flag()
        # handled=True：标志留给 RunControl 在检查点生效后自行删除（停止后删除标志）

    def note_after_current_cleared(self):
        """主程序已消费 after_current（已删 stop.flag）：清掉本地去重签名。"""
        self._last_flag_sig = None

    # ---- command.json（开始/预演/暂停/继续/急停/本单后停 统一通道） ----
    def _poll_command(self):
        cmd = read_command()
        if not cmd:
            self._last_cmd_sig = None
            return
        act = str(cmd.get("action") or "").strip().lower()
        sig = f"{act}|{cmd.get('ts')}|{cmd.get('id', '')}"
        if sig == self._last_cmd_sig:
            clear_command()
            return
        self._last_cmd_sig = sig
        cb = self.on_command
        try:
            if cb is None:
                self.log(f"[浮窗] 收到命令 {act}，但主程序未注册命令处理（已忽略并删除 command.json）")
            else:
                cb(act, cmd)
        except Exception as e:
            self.log(f"[浮窗] 处理命令 {act or '?'} 失败：{type(e).__name__}: {e}")
        finally:
            # 执行后删除命令文件（start 在起线程/拒绝后也算已处理）
            clear_command()

    # ---- cmd 队列 ----
    def _poll_cmds(self):
        for path, payload in list_cmds():
            cmd = str(payload.get("cmd") or "")
            try:
                if cmd == "log":
                    txt = str(payload.get("text") or "").strip()
                    if txt:
                        self.log(txt)
                else:
                    fn = self.handlers.get(cmd)
                    if fn is None:
                        self.log(f"[浮窗] 收到未知命令：{cmd}（已忽略）")
                    else:
                        res = fn(payload)
                        if isinstance(res, str) and res.strip():
                            self.log(res.strip())
            except Exception as e:
                self.log(f"[浮窗] 执行命令 {cmd or '?'} 失败：{type(e).__name__}: {e}")
            finally:
                remove_cmd(path)

    # ---- state.json ----
    def _publish_state(self):
        prov = self.state_provider
        if prov is None:
            return
        st = prov()
        if not isinstance(st, dict):
            return
        now = time.time()
        st.setdefault("pid", os.getpid())
        st.setdefault("app", APP_NAME)
        st.setdefault("version", APP_VERSION)
        try:
            sig = json.dumps({k: v for k, v in st.items()
                              if k not in ("ts", "updated", "elapsed_sec", "hb")},
                             sort_keys=True, ensure_ascii=False, default=str)
        except Exception:
            sig = str(now)
        if sig != self._last_sig or now - self._last_write >= 1.0:
            st["hb"] = now
            if write_state(st):
                self._last_sig = sig
                self._last_write = now