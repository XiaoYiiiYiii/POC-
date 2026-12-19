# -*- coding: utf-8 -*-
"""
自适应节奏调节器（越用越快，失败自动回退）
============================================
思路：
  * 每类等待动作一个 key（如弹窗打开、搜索结果、确认带回、货位下拉、参照弹窗）。
  * 每步记录当前等待档位 delay（秒），持久化到 poc_tuner.json，下次启动沿用。
  * 有就绪探测(predicate)时：轮询到就绪为止，按“实际就绪耗时 × 1.15 余量”平滑收敛档位，
    多次成功后等待逐步缩短；超时未就绪则把档位加大一档兜底。
  * 没有就绪探测的纯盲等点：按当前档位 sleep，由外部用 report() 反馈成功/失败再调整。
  * 档位有下限 floor（防压到点空）和上限 cap（防异常等待过长）。

安全约束：
  * 初始档位取代码里的实测默认值，不会一上来就压到很短。
  * 单次只做平滑调整，不会一步到位；失败方向是回退加大，宁可慢一点也不抢点。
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

# 各 key 的默认等待（秒）、下限、上限
_DEFAULTS = {
    "in_dlg_open":   {"default": 0.70, "floor": 0.30, "cap": 1.60},  # 明细新增→存货查询窗弹出
    "in_search":     {"default": 0.80, "floor": 0.35, "cap": 1.60},  # 搜索后结果列表加载
    "in_check":      {"default": 0.30, "floor": 0.15, "cap": 0.80},  # 勾选行后短等
    "in_confirm":    {"default": 0.70, "floor": 0.30, "cap": 1.60},  # 确认带回→明细行出现
    "slot_open":     {"default": 0.45, "floor": 0.25, "cap": 1.20},  # 货位下拉展开
    "slot_pick":     {"default": 0.35, "floor": 0.20, "cap": 1.00},  # 货位选项带回
    "ref_popup":     {"default": 0.80, "floor": 0.35, "cap": 1.60},  # 参照弹窗弹出
}


class AdaptiveTuner:
    def __init__(self, path: str = TUNER_PATH):
        self.path = path
        self.data = {}
        self._load()

    def _load(self):
        try:
            if os.path.exists(self.path):
                with open(self.path, "r", encoding="utf-8") as f:
                    self.data = json.load(f) or {}
        except Exception:
            self.data = {}

    def _save(self):
        try:
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _entry(self, key: str) -> dict:
        d = _DEFAULTS.get(key)
        default = d["default"] if d else 0.3
        floor = d["floor"] if d else 0.15
        cap = d["cap"] if d else max(default, 1.2)
        e = self.data.setdefault(key, {
            "delay": default, "floor": floor, "cap": cap,
            "hits": 0, "miss": 0,
        })
        # 兜底补齐字段 / 校正边界
        e.setdefault("floor", floor); e.setdefault("cap", cap)
        e["delay"] = min(e["cap"], max(e["floor"], float(e.get("delay", default))))
        return e

    def get(self, key: str) -> float:
        return self._entry(key)["delay"]

    def observe(self, key: str, ready_sec: float, ready: bool):
        """根据本次结果更新档位。ready=True 按实测耗时收敛；False 回退加大。"""
        e = self._entry(key)
        if ready:
            e["hits"] = e.get("hits", 0) + 1
            target = max(e["floor"], ready_sec * 1.15)  # 实测就绪 +15% 余量
            # 平滑下移：当前档与目标加权，逐步逼近实测值
            e["delay"] = max(e["floor"], min(e["cap"], 0.6 * e["delay"] + 0.4 * target))
        else:
            e["miss"] = e.get("miss", 0) + 1
            e["delay"] = min(e["cap"], e["delay"] * 1.30 + 0.08)
        self._save()

    def report(self, key: str, ok: bool):
        """无探测点的外部反馈：成功缓慢提速，失败回退加大。"""
        e = self._entry(key)
        if ok:
            e["hits"] = e.get("hits", 0) + 1
            e["delay"] = max(e["floor"], min(e["cap"], e["delay"] * 0.92))
        else:
            e["miss"] = e.get("miss", 0) + 1
            e["delay"] = min(e["cap"], e["delay"] * 1.30 + 0.08)
        self._save()

    def wait(self, key: str, predicate, timeout: float = 3.0, interval: float = 0.1) -> bool:
        """轮询等待 predicate 就绪，学习实际就绪耗时。返回是否就绪。"""
        e = self._entry(key)
        t0 = time.time()
        # 先按当前档位首等，再进入轮询
        time.sleep(e["delay"])
        ready = False
        while time.time() - t0 < timeout:
            try:
                if predicate():
                    ready = True
                    break
            except Exception:
                pass
            time.sleep(interval)
        ready_sec = time.time() - t0
        self.observe(key, ready_sec, ready)
        return ready

    def sleep(self, key: str):
        """纯盲等点：按当前档位 sleep（不含探测）。"""
        time.sleep(self._entry(key)["delay"])
