# -*- coding: utf-8 -*-
"""
自适应节奏调节器 v2（越用越熟练，失败自动回退，校验步骤不压缩）
================================================================
* 每个操作步骤一个 key（弹窗等待、新增明细、填单元格、保存、开单等），统计：
  调用次数 / 成功 / 失败 / 成功率 / 平均耗时 / 最近耗时 / 连续成功次数 / 当前间隔。
* 连续成功：每次按设定步长 step 逐步缩小间隔，最小不低于下限 floor（默认 0.30s）。
* 一旦超时或失败：立即把间隔加大一档 up_step 并回退（由调用方重试），最大不超过上限 cap。
* floor / cap / step / up_step 为可配置设置项（保存在 data/poc_tuner.json 的 _settings），
  冷启动取保守默认值（_DEFAULTS），跑一段时间连续成功后才逐步收窄并持久化。
* 稳定定位方式与等待时长用 remember_locator() 记入本地配置 _locators，下次直接复用。
* 校验/回读步骤（verify_wait）一律使用固定轮询间隔，不读、不改自适应档位，避免为了快牺牲正确性。
"""
import json
import os
import time

HERE = os.path.dirname(os.path.abspath(__file__))

# 自适应参数是本机状态，放 data/（git 忽略，避免 pull 覆盖）
try:
    from poc_paths import cfg as _cfg_path
except Exception:
    def _cfg_path(name, create=True):
        return os.path.join(HERE, name)

TUNER_PATH = _cfg_path("poc_tuner.json")

# 可配置的全局上下限与步长（默认值：冷启动保守；下限默认不小于 0.3 秒）
DEFAULT_SETTINGS = {
    "floor": 0.30,     # 最小间隔（秒）
    "cap": 3.00,       # 最大间隔（秒）
    "step": 0.05,      # 连续成功后每次缩小的步长（秒）
    "up_step": 0.20,   # 失败后立即加大的一档（秒）
}

# 预演模式（只填不保存）：使用独立档位，最低 0.10s、最高 0.30s；
# 预演统计单独存放在 _preview 段，不污染正式模式的自适应结果。
PREVIEW_FLOOR = 0.10
PREVIEW_CAP = 0.30

# 各步骤默认等待（秒），冷启动取保守值
_DEFAULTS = {
    "in_dlg_open":   {"default": 0.70, "floor": 0.30, "cap": 2.50},  # 明细新增→存货查询窗弹出
    "in_search":     {"default": 0.80, "floor": 0.30, "cap": 2.50},  # 搜索后结果列表加载
    "in_check":      {"default": 0.35, "floor": 0.30, "cap": 1.50},  # 勾选行后短等
    "in_confirm":    {"default": 0.70, "floor": 0.30, "cap": 2.50},  # 确认带回→明细行出现
    "slot_open":     {"default": 0.50, "floor": 0.30, "cap": 2.00},  # 货位下拉展开
    "slot_pick":     {"default": 0.40, "floor": 0.30, "cap": 1.80},  # 货位选项带回
    "ref_popup":     {"default": 0.80, "floor": 0.30, "cap": 2.50},  # 参照弹窗弹出
    "popup_wait":    {"default": 0.80, "floor": 0.30, "cap": 2.50},  # 通用参照/明细弹窗等待
    "detail_add":    {"default": 0.50, "floor": 0.30, "cap": 2.00},  # 点明细【新增】
    "cell_fill":     {"default": 0.40, "floor": 0.30, "cap": 2.00},  # 单元格写入前间隔
    "save_click":    {"default": 0.60, "floor": 0.30, "cap": 2.50},  # 点【保存】
    "approve_click": {"default": 0.50, "floor": 0.30, "cap": 2.50},  # 点【审核】
    "open_doc":      {"default": 0.80, "floor": 0.30, "cap": 3.00},  # 开新单据窗
    "header_pick":   {"default": 0.50, "floor": 0.30, "cap": 2.00},  # 选表头字段
    "enter_row":     {"default": 0.60, "floor": 0.30, "cap": 2.50},  # 明细行整行录入
}

# 这些 key 属于校验/回读类：永不参与压缩（只记录统计，不改间隔）
NON_COMPRESSIBLE_PREFIXES = ("verify", "review", "readback", "check_")


class AdaptiveTuner:
    def __init__(self, path: str = TUNER_PATH, settings: dict = None):
        self.path = path
        self.data = {}
        self.settings = dict(DEFAULT_SETTINGS)
        self.mode = "normal"
        # 可中断睡眠钩子：由录入客户端注入 RunControl.checkpoint，保证盲等期间也能 1 秒内响应急停/暂停
        self.interrupt_cb = None
        self._load()
        if settings:
            self.set_settings(**settings)

    # ---------- 持久化 ----------
    def _load(self):
        try:
            if os.path.exists(self.path):
                with open(self.path, "r", encoding="utf-8") as f:
                    self.data = json.load(f) or {}
        except Exception:
            self.data = {}
        if not isinstance(self.data, dict):
            self.data = {}
        st = self.data.get("_settings")
        if isinstance(st, dict):
            for k in ("floor", "cap", "step", "up_step"):
                try:
                    if st.get(k) is not None:
                        self.settings[k] = float(st[k])
                except Exception:
                    pass
        self._sanitize_settings()
        if not isinstance(self.data.get("_locators"), dict):
            self.data["_locators"] = {}
        if not isinstance(self.data.get("_preview"), dict):
            self.data["_preview"] = {}

    # ---------- 运行模式 ----------
    def set_mode(self, mode: str):
        """preview=预演模式（0.10~0.30s 独立档位）；normal=正式模式（沿用原自适应参数）。"""
        m = str(mode or "normal").strip().lower()
        self.mode = "preview" if m in ("preview", "dry_run", "预演") else "normal"
        if self.mode == "preview":
            self.data.setdefault("_preview", {})
        return self.mode

    def get_mode(self) -> str:
        return self.mode

    def _sanitize_settings(self):
        s = self.settings
        try:
            s["floor"] = max(0.05, float(s.get("floor", 0.30)))
            s["cap"] = max(s["floor"] + 0.1, float(s.get("cap", 3.0)))
            s["step"] = max(0.005, float(s.get("step", 0.05)))
            s["up_step"] = max(0.02, float(s.get("up_step", 0.20)))
        except Exception:
            s.update(DEFAULT_SETTINGS)
        # 与各 key 自带的硬下限/硬上限取交集，防止用户把下限设得比安全值还低
        # （全局 floor 默认 0.30；如用户手工调低，也至少保留 0.05 硬底线）

    def _save(self):
        try:
            d = os.path.dirname(os.path.abspath(self.path))
            if d:
                os.makedirs(d, exist_ok=True)
            self.data["_settings"] = dict(self.settings)
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
                f.flush()
                try:
                    os.fsync(f.fileno())
                except Exception:
                    pass
            os.replace(tmp, self.path)
        except Exception:
            pass

    # ---------- 设置 ----------
    def get_settings(self) -> dict:
        return dict(self.settings)

    def set_settings(self, floor=None, cap=None, step=None, up_step=None) -> dict:
        if floor is not None:
            self.settings["floor"] = float(floor)
        if cap is not None:
            self.settings["cap"] = float(cap)
        if step is not None:
            self.settings["step"] = float(step)
        if up_step is not None:
            self.settings["up_step"] = float(up_step)
        self._sanitize_settings()
        # 把已有 key 的当前间隔重新夹到新范围内
        for k in list(self.data.keys()):
            if k.startswith("_"):
                continue
            e = self.data.get(k)
            if isinstance(e, dict) and "delay" in e:
                lo, hi = self._bounds(k)
                try:
                    e["delay"] = min(hi, max(lo, float(e["delay"])))
                except Exception:
                    pass
        self._save()
        return dict(self.settings)

    def _bounds(self, key: str):
        if self.mode == "preview":
            return PREVIEW_FLOOR, PREVIEW_CAP
        d = _DEFAULTS.get(key) or {}
        lo = max(float(d.get("floor", 0.30)), float(self.settings["floor"]))
        hi = min(float(d.get("cap", 3.0)), float(self.settings["cap"]))
        if hi <= lo:
            hi = lo + max(0.10, float(self.settings["up_step"]))
        return lo, hi

    def _store(self) -> dict:
        if self.mode == "preview":
            st = self.data.get("_preview")
            if not isinstance(st, dict):
                st = {}
                self.data["_preview"] = st
            return st
        return self.data

    def _entry(self, key: str) -> dict:
        d = _DEFAULTS.get(key)
        default = d["default"] if d else 0.5
        lo, hi = self._bounds(key)
        store = self._store()
        e = store.get(key)
        if not isinstance(e, dict):
            e = {}
        e.setdefault("delay", min(hi, max(lo, default)))
        e.setdefault("hits", 0)
        e.setdefault("miss", 0)
        e.setdefault("calls", 0)
        e.setdefault("total_sec", 0.0)
        e["hits"] = int(e.get("hits", 0))
        e["miss"] = int(e.get("miss", 0))
        e["calls"] = int(e.get("calls", 0))
        e.setdefault("consecutive_success", 0)
        e.setdefault("last_elapsed", 0.0)
        e.setdefault("last_ok", None)
        e["floor"] = lo
        e["cap"] = hi
        e["default"] = default
        try:
            e["delay"] = min(hi, max(lo, float(e.get("delay", default))))
        except Exception:
            e["delay"] = min(hi, max(lo, default))
        store[key] = e
        return e

    def get(self, key: str) -> float:
        return float(self._entry(key)["delay"])

    @staticmethod
    def _is_verify_key(key: str) -> bool:
        k = str(key or "").lower()
        return k.startswith(NON_COMPRESSIBLE_PREFIXES)

    # ---------- 结果反馈 ----------
    def _apply_result(self, e: dict, ok: bool, elapsed_sec: float = None):
        e["calls"] += 1
        if elapsed_sec is not None:
            try:
                el = max(0.0, float(elapsed_sec))
                e["total_sec"] = round(float(e.get("total_sec", 0.0)) + el, 4)
                e["last_elapsed"] = round(el, 4)
            except Exception:
                pass
        e["last_ok"] = bool(ok)
        if ok:
            e["hits"] += 1
            e["consecutive_success"] = int(e.get("consecutive_success", 0)) + 1
            # 连续成功：按设定步长逐步缩小，最低到下限 floor
            step = float(self.settings["step"]) if self.mode != "preview" else 0.05
            e["delay"] = max(float(e["floor"]), float(e["delay"]) - step)
        else:
            e["miss"] += 1
            e["consecutive_success"] = 0
            # 失败/超时：立即把间隔加大一档（重试由调用方执行），最高到上限 cap
            up = float(self.settings["up_step"]) if self.mode != "preview" else 0.20
            e["delay"] = min(float(e["cap"]), float(e["delay"]) + up)

    def record(self, key: str, elapsed_sec: float, ok: bool):
        """记录一次步骤耗时与成败，并按步长调整该步骤间隔（校验类 key 只统计不改档）。"""
        e = self._entry(key)
        if self._is_verify_key(key):
            # 校验步骤：只累计统计，不改变自适应间隔（保持固定/保守节奏）
            e["calls"] += 1
            if elapsed_sec is not None:
                e["total_sec"] = round(float(e.get("total_sec", 0.0)) + max(0.0, float(elapsed_sec)), 4)
                e["last_elapsed"] = round(max(0.0, float(elapsed_sec)), 4)
            e["last_ok"] = bool(ok)
            if ok:
                e["hits"] += 1
            else:
                e["miss"] += 1
            self._save()
            return
        self._apply_result(e, ok, elapsed_sec)
        self._save()

    def report(self, key: str, ok: bool, elapsed: float = None):
        """外部反馈：成功缩一档，失败加大一档并持久化。"""
        self.record(key, elapsed, ok)

    def observe(self, key: str, ready_sec: float, ready: bool):
        """等待探测结果（兼容旧接口）：成功缩一档，超时/未就绪加大一档。"""
        self.record(key, ready_sec, bool(ready))

    def success_rate(self, key: str) -> float:
        e = self._entry(key)
        calls = e["hits"] + e["miss"]
        return (e["hits"] / calls) if calls > 0 else 0.0

    def run_with_retry(self, key: str, fn, retries: int = 2):
        """执行 fn：成功按步长收窄；一旦异常/超时立即加大一档、按新档位等待后重试（到上限封顶）。
        仅用于可安全重试的幂等步骤（查找/选控件/等待），保存/审核等非幂等动作不要走这里。"""
        last = None
        for attempt in range(0, max(0, int(retries)) + 1):
            t0 = time.time()
            try:
                r = fn()
                self.record(key, time.time() - t0, True)
                return r
            except Exception as e:
                last = e
                self.record(key, time.time() - t0, False)
                if attempt < retries:
                    time.sleep(self.get(key))
        if last is not None:
            raise last
        return None

    def snapshot(self) -> dict:
        """导出各步骤统计（供设置页/日志查看）；预演模式导出预演独立档位。"""
        out = {}
        store = self._store()
        for k in list(_DEFAULTS.keys()) + [x for x in store if not str(x).startswith("_")]:
            if k in out:
                continue
            e = self._entry(k)
            calls = e["hits"] + e["miss"]
            out[k] = {
                "delay": round(float(e["delay"]), 3),
                "floor": e["floor"], "cap": e["cap"],
                "calls": calls, "hits": e["hits"], "miss": e["miss"],
                "success_rate": round(self.success_rate(k), 3),
                "consecutive_success": int(e.get("consecutive_success", 0)),
                "avg_sec": round(float(e.get("total_sec", 0.0)) / calls, 3) if calls else 0.0,
                "last_elapsed": e.get("last_elapsed", 0.0),
            }
        return out

    # ---------- 定位方式缓存 ----------
    def remember_locator(self, name: str, info: dict):
        """把稳定的控件定位方式/等待时长写入本地配置，下次直接复用。"""
        loc = self.data.setdefault("_locators", {})
        rec = dict(loc.get(name) or {})
        rec.update(info or {})
        rec["updated"] = time.strftime("%Y-%m-%d %H:%M:%S")
        rec["reuse_count"] = int(rec.get("reuse_count", 0)) + 1
        loc[name] = rec
        self._save()

    def get_locator(self, name: str) -> dict:
        loc = self.data.get("_locators")
        if isinstance(loc, dict) and isinstance(loc.get(name), dict):
            return dict(loc[name])
        return {}

    # ---------- 等待 / 睡眠 ----------
    def _isleep(self, seconds):
        """分段可中断睡眠：每 0.08s 调一次 interrupt_cb（RunControl.checkpoint），
        确保盲等/轮询里按 Esc 或浮窗急停也能在 1 秒内生效。"""
        cb = getattr(self, "interrupt_cb", None)
        end = time.time() + max(0.0, float(seconds or 0))
        while True:
            if cb is not None:
                cb()     # 异常（含 StopTaskError）直接向上抛给录入流程
            remain = end - time.time()
            if remain <= 0:
                break
            time.sleep(min(0.08, remain))

    def wait(self, key: str, predicate, timeout: float = 3.0, interval: float = 0.1) -> bool:
        """轮询等待 predicate 就绪，按实际结果调整档位。返回是否就绪。"""
        t0 = time.time()
        if self._is_verify_key(key):
            # 校验类等待：不压缩、不调整，固定轮询
            ready = False
            while time.time() - t0 < timeout:
                try:
                    if predicate():
                        ready = True
                        break
                except Exception:
                    pass
                self._isleep(interval)
            self.record(key, time.time() - t0, ready)
            return ready
        e = self._entry(key)
        # 先按当前档位首等（不低于下限），再进入轮询
        self._isleep(max(float(e["floor"]), float(e["delay"])))
        ready = False
        while time.time() - t0 < timeout:
            try:
                if predicate():
                    ready = True
                    break
            except Exception:
                pass
            self._isleep(interval)
        self.observe(key, time.time() - t0, ready)
        return ready

    def verify_wait(self, key: str, predicate, timeout: float = 3.0, interval: float = 0.15) -> bool:
        """校验/回读专用等待：固定轮询间隔，绝不读取或修改自适应档位（只记录统计）。"""
        t0 = time.time()
        ready = False
        while time.time() - t0 < timeout:
            try:
                if predicate():
                    ready = True
                    break
            except Exception:
                pass
            self._isleep(interval)
        e = self._entry("verify_" + str(key or "step"))
        e["calls"] += 1
        el = time.time() - t0
        e["total_sec"] = round(float(e.get("total_sec", 0.0)) + el, 4)
        e["last_elapsed"] = round(el, 4)
        e["last_ok"] = bool(ready)
        if ready:
            e["hits"] += 1
        else:
            e["miss"] += 1
        self._save()
        return ready

    def sleep(self, key: str):
        """纯盲等点：按当前档位 sleep（校验类不压缩，走下限固定等待）。分段可中断。"""
        if self._is_verify_key(key):
            self._isleep(0.10 if self.mode == "preview" else float(self.settings["floor"]))
            return
        self._isleep(self.get(key))