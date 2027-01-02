# -*- coding: utf-8 -*-
"""
POC 出入库助手（本地窗体）
==========================
页签一 · 出入库清单：选择 领用出库 / 采购入库 / 调拨入库(转入)，读表预览、分组汇总、导出 CSV。
页签二 · 结存对账：读取表格结存，与 POC 原料库存查询比对，列出件数/重量差额与调平建议。

运行：python poc_assistant.py
默认空跑：只读表、出清单，不碰 POC。
"""
import os
import re
import csv
import glob
import json
import threading
import time
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import poc_core as core
import poc_run_audit as _ra
import poc_enhance as enh
import ui_kit as uik
try:
    import ttkbootstrap as _tb
except Exception:
    _tb = None

try:
    from poc_runcontrol import StopTaskError
except Exception:
    class StopTaskError(BaseException):
        """占位：poc_runcontrol 未加载时永不抛出，仅保证 except 子句合法。"""
        def __init__(self, reason="用户急停（Esc）"):
            super().__init__(reason)
            self.reason = reason

HERE = os.path.dirname(os.path.abspath(__file__))

# 真实配置统一放 data/（git 忽略），缺失时从 config.example/ 自动生成
try:
    from poc_paths import cfg as _cfg_path
except Exception:
    def _cfg_path(name, create=True):
        return os.path.join(HERE, name)

ADJ_LEDGER = _cfg_path("poc_adjust_ledger.json")


def _adj_key(date, kind, batch, grade=""):
    import re
    b = re.sub(r"\s+", "", str(batch or "")).upper()
    g = re.sub(r"\s+", "", str(grade or "")).upper()
    return f"{date}|{kind}|{b}|{g}"


def adj_ledger_get(date, kind, batch, grade=""):
    """查补平台账：命中返回 {doc_no, pieces, ts}。补平单独一份台账，
    不能和录入台账混存——同批号同日期会被录入流程的记录覆盖掉。"""
    try:
        with open(ADJ_LEDGER, "r", encoding="utf-8") as f:
            data = json.load(f)
        return (data.get("rows") or {}).get(_adj_key(date, kind, batch, grade))
    except Exception:
        return None


def adj_ledger_put(date, kind, batch, grade, doc_no, pieces, weight=0.0):
    from datetime import datetime as _dt
    try:
        data = {}
        if os.path.exists(ADJ_LEDGER):
            try:
                with open(ADJ_LEDGER, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = {}
        data.setdefault("rows", {})[_adj_key(date, kind, batch, grade)] = {
            "date": date, "kind": kind, "batch": str(batch or "").strip(),
            "grade": str(grade or "").strip(), "doc_no": str(doc_no or "").strip(),
            "pieces": float(pieces or 0), "weight": float(weight or 0),
            "ts": _dt.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        tmp = ADJ_LEDGER + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, ADJ_LEDGER)
    except Exception:
        pass

# 录入类型下拉 → (方向键, 该类型对应的行 kind)；顺序即下拉顺序，采购入库放最上面
RECORD_TYPES = {
    "采购+调拨入库": ("inbound_mixed", ("purchase", "transfer")),
    "采购入库": ("inbound_purchase", ("purchase",)),
    "领用出库": ("outbound", ("领用", "转出")),
    "调拨入库(转入)": ("inbound_transfer", ("transfer",)),
}


class _DateSyncError(RuntimeError):
    """读取 POC 前日期同步失败（含「当前仍为 X 月 X 日，已停止读取」），调用方必须停止读取。"""


class _ListNotOpenError(RuntimeError):
    """POC 目标列表页未打开（点击入口/重试后仍无列表窗口）：不误判日期、不直接熔断，提示把 POC 置前后重连。"""


def _latest_sheet_name(names):
    """从页签列表里挑业务日期最大的那一页（如 12月20日）；解析不出日期时退回第一页。"""
    import poc_preflight as _pf
    best, best_d = "", ""
    for n in names or []:
        d = _pf.parse_date(n)
        if d and d > best_d:
            best, best_d = n, d
    if best:
        return best
    return (list(names or [""]) or [""])[0]


class AssistantApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title("POC 出入库助手")
        try:
            _ico = os.path.join(HERE, "app.ico")
            if os.path.exists(_ico):
                root.iconbitmap(default=_ico)
        except Exception:
            pass
        root.geometry("1280x840")
        root.minsize(1080, 720)
        self.cfg = core.load_config()
        # 领用出库/其他出库默认表头配置：操作人、领用人（POC 参照里的『名称』，需能精确匹配）
        _fo = self.cfg.get("fixed_outbound") or {}
        _changed = False
        if not str(_fo.get("operator") or "").strip():
            _fo["operator"] = "玻璃厂生产公用"; _changed = True
        # 旧默认『生产部』在 POC 领用人参照中不存在（只有 华恒生产部 / 抱古生产部），迁移为 华恒生产部
        if str(_fo.get("receiver") or "").strip() in ("", "生产部"):
            _fo["receiver"] = "华恒生产部"; _changed = True
        self.cfg["fixed_outbound"] = _fo
        if _changed:
            try:
                core.save_config(dict(self.cfg, sheet_name=""))
            except Exception:
                pass
        self.out_operator_var = tk.StringVar(value=str(_fo.get("operator") or "玻璃厂生产公用"))
        self.out_receiver_var = tk.StringVar(value=str(_fo.get("receiver") or "华恒生产部"))
        self.max_rows_var = tk.StringVar(value=str(_fo.get("max_rows_per_doc") or 30))
        self.rows = []
        # 全方向内存缓存：一次读盘解析全部方向到 _all_rows，切方向只按 kind 过滤
        self._all_rows = []
        self._data_loaded = False
        self._src_sig = None             # {"source_path","source_mtime_ns","source_size"}
        self._src_size = None
        self._load_count = 0
        self._last_load_elapsed = 0.0
        self._source_check_busy = False
        self._pending_source_check = None
        self._last_source_check_err = ""
        self._dismissed_sig = None
        self._auto_sheet_check_busy = False
        self.direction = tk.StringVar(value="inbound_mixed")
        # 开始录入的“录入类型”下拉（采购+调拨入库 / 采购入库 / 领用出库 / 调拨入库），与单据方向单选联动
        self.record_dir = tk.StringVar(value="采购+调拨入库")
        # ---- 方向切换：防抖 / 后台加载 / 加载提示 / 列表页复用缓存 ----
        self._dir_radios = {}             # key -> Radiobutton 控件引用
        self._dir_switch_after_id = None  # 防抖定时器
        self._dir_switch_gen = 0          # 递增代数：旧选择/旧线程结果作废
        self._dir_switching = False       # 正在切换（含防抖等待/后台加载），期间暂停自动刷新
        self._dir_switch_loading_var = tk.StringVar(value="")
        self.dir_loading_lbl = None
        self._dir_load_cache = {}         # key -> {"ts", "rows", "list_name"} 同一次运行短期复用
        self._page_not_ready_dirs = {}    # key -> {"reason", "ts"} 页面未就绪禁止开单
        self._dir_load_reuse_ttl = 60.0   # 本地清单短期复用秒数
        self._dir_switch_log = []         # 最近切换日志摘要（测试/排查用）
        # 清单块顺序：in_first 入库在上 / out_first 出库在上
        self.order_var = tk.StringVar(value="in_first")
        # 自动刷新：定时重读本地文件，文件被 WPS 同步更新后自动刷新界面
        self.auto_var = tk.BooleanVar(value=True)
        self.auto_interval = int(self.cfg.get("auto_refresh_sec", 30))
        self._src_path = None
        self._last_mtime = None
        self._src_size = None
        # 页签跟随：False=自动跟随报表最新日期；True=用户手动选了历史页签，本次会话保持
        self.sheet_manual = False
        self._sheet_seen = []          # 上次读到的页签列表，用于判断是否新增最新日期

        # 对账状态
        self.balance_rows = []
        self.poc_stock = {}
        # POC 已有单据明细缓存：优先复用当天本地落盘，启动不必重连 POC 逐条读取
        _today_iso = __import__("datetime").date.today().isoformat()
        self.poc_details = self._cached_details_for(_today_iso)
        self._poc_details_date = _today_iso if self.poc_details else ""
        self.poc_read_ok = bool(self.poc_details)   # 是否已从 POC / 缓存拿到可信明细
        self.poc_read_error = ""
        self.poc_state = "unknown"      # unknown / ok / fail（fail 时禁止录入）
        self.poc_fail_msg = ""
        self.poc_date_sync_failed = False  # 最近一次读取是否因「POC 日期切换失败」被中止
        self.poc_list_not_open = False       # 最近一次读取是否因「POC 目标列表页未打开」被中止（不熔断）
        # 四个 POC 行为开关（持久化到 data 下配置）：
        #   启动后自动连接 POC —— 默认关闭；关闭时启动/自动刷新都不碰 POC 任何页面
        #   自动比对 POC     —— 默认取消勾选；勾选后手动读表才自动复用当天缓存/连接比对
        #   读取前自动同步 POC 日期 —— 默认勾选；读/录前先把 POC 列表日期对齐到业务日期
        #   切换方向时自动打开 POC 列表 —— 默认关闭；关闭时切换方向只读本地清单，绝不连接/导航/查询 POC
        self.auto_connect_var = tk.BooleanVar(value=bool(self.cfg.get("auto_connect_poc", False)))
        self.auto_mark_var = tk.BooleanVar(value=bool(self.cfg.get("auto_mark_poc", False)))
        self.auto_sync_date_var = tk.BooleanVar(value=bool(self.cfg.get("auto_sync_poc_date", True)))
        self.auto_open_list_on_dir_var = tk.BooleanVar(
            value=bool(self.cfg.get("auto_open_poc_list_on_dir", False)))
        self.diff_rows = []
        self.only_diff = tk.BooleanVar(value=True)
        # 补平：当前计划 / 失败待重跑条目（两段式执行用）
        self._adjust_plan = None
        self._adjust_fail_plan = {"inbound": [], "outbound": []}
        self._adjust_running = False
        # POC 库存基准是否可信：只有「导入 POC 导出表」或「界面完整回读（行号连续+合计一致+与导出表交叉核对）」才可信；
        # 读取不完整 / 与导出表差异过大 / 补平后重读失败 → 一票否决，直接禁用『执行补平』。
        self.poc_stock_valid = False
        self.poc_stock_source = ""          # "export" 导出表 / "poc_ui" 界面完整回读
        self.poc_stock_invalid_reason = ""
        self._poc_export_sig = None       # 已加载 POC 导出表的（路径, mtime_ns, size）
        self._poc_export_loaded_path = ""
        self._stock_busy = False
        self.poc_export_var = tk.StringVar()
        self.sort_col = None
        self.sort_reverse = False

        # ---- 增强能力 ----
        self.enh_log = enh.OperationLog()
        self.ckpt = enh.Checkpoint()
        self.runner = enh.OneClickRunner()
        self.speed_var = tk.StringVar(value="稳健（推荐）")
        self.enh_busy = False
        self.enh_status = tk.StringVar(value="就绪")
        self.map_result = {}           # 智能表头识别结果
        self.sess = None               # 当前操作日志会话

        # 定重重量差方向：1 = 结存−应有；-1 = 应有−结存
        self.fix_diff_sign = tk.IntVar(value=1)
        # 表头按列筛选：{表标识: {列: 允许值集合}}，空集合=不过滤
        self.bal_filters = {}
        self.fix_filters = {}

        # 申请单 × 库存报表 核对
        self.req_data = []
        self.req_var = tk.StringVar()
        self.req_sheet_var = tk.StringVar()
        self.req_filters = {}
        self.req_sort_col = None
        self.req_sort_reverse = False

        # ---- 断点续跑 / 日志导出 / 自适应调速（2026-12-20 新增） ----
        try:
            import log_manager as _lm
            import poc_resume as _pr
            import adaptive_tuner as _at
            self._log_manager = _lm
            self._resume_mod = _pr
            self._adaptive_mod = _at
        except Exception as _e:
            self._log_manager = None
            self._resume_mod = None
            self._adaptive_mod = None
        self._run_log_lines = []      # 本次运行日志片段（导出本次错误用）
        self._run_fail_shots = []     # 本次运行失败截屏路径（导出本次错误用）
        self._run_ctx_lock = __import__("threading").Lock()
        self._run_progress = None     # 当前 TaskProgress
        self._run_watchdog = None
        self._poc_io_busy = False     # 正在连接/读取/录入 POC（与自动刷新严格隔离）
        self._task_prog_busy = False
        # 设置页变量：自适应调速 / 日志
        _atcfg = dict(self.cfg.get("adaptive_control") or {})
        self.tune_floor_var = tk.StringVar(value=str(_atcfg.get("floor", 0.30)))
        self.tune_cap_var = tk.StringVar(value=str(_atcfg.get("cap", 3.00)))
        self.tune_step_var = tk.StringVar(value=str(_atcfg.get("step", 0.05)))
        self.tune_upstep_var = tk.StringVar(value=str(_atcfg.get("up_step", 0.20)))
        # ---- POC 看门狗（分级探测 + 忙碌自动恢复）设置 ----
        _wdcfg = dict(self.cfg.get("watchdog") or {})
        self.wd_msg_timeout_var = tk.StringVar(value=str(int(_wdcfg.get("msg_timeout_ms") or 5000)))
        self.wd_busy_wait_var = tk.StringVar(value=str(float(_wdcfg.get("busy_wait_sec") or 45)))
        self.wd_probe_interval_var = tk.StringVar(value=str(float(_wdcfg.get("probe_interval_sec") or 2.0)))
        self.wd_confirm_count_var = tk.StringVar(value=str(int(_wdcfg.get("confirm_count") or 3)))
        self.wd_recover_retries_var = tk.StringVar(
            value=str(int(_wdcfg.get("recover_retries") if _wdcfg.get("recover_retries") is not None else 2)))
        self.wd_auto_dismiss_var = tk.BooleanVar(value=bool(_wdcfg.get("auto_dismiss_popup", True)))
        self.poc_health_var = tk.StringVar(value="")
        self._last_run_progress_text = ""
        self._watchdog_busy_text = ""
        self._last_wd_busy_log = ""
        # ---- 运行控制（系统级全局热键 + 可恢复暂停/急停/单步）----
        _hkcfg = dict(self.cfg.get("hotkeys") or {})
        self.hk_pause_var = tk.StringVar(value=str(_hkcfg.get("pause") or "F9"))
        self.hk_step_var = tk.StringVar(value=str(_hkcfg.get("step") or "F10"))
        self.hk_stop_var = tk.StringVar(value=str(_hkcfg.get("stop") or "Escape"))
        try:
            import poc_runcontrol as _rc_mod
            self._runcontrol_mod = _rc_mod
            self.run_control = _rc_mod.RunControl(
                log=self._log, ui=self._ui,
                state_cb=self._on_runcontrol_state,
                keys={"pause": self.hk_pause_var.get(),
                      "step": self.hk_step_var.get(),
                      "stop": self.hk_stop_var.get()})
        except Exception as _e:
            self._runcontrol_mod = None
            self.run_control = None
            self._log(f"[运行控制] 初始化失败：{_e}")
        # ---- 日志控制浮窗（独立进程，_poc_data/float 文件 IPC）----
        try:
            import poc_float_ipc as _fipc
            self._float_ipc = _fipc
        except Exception as _e:
            self._float_ipc = None
            self._log(f"[浮窗] IPC 模块加载失败：{_e}")
        self._float_bridge = None
        self._float_proc = None
        self._today_lock = threading.Lock()
        self._today_stats = None
        self._float_ctx = {"warehouse": "", "direction": "", "biz_date": ""}
        self._float_run_started = 0.0
        self._float_stage = ""
        self._cache_mb = 0.0
        self._cache_limit_mb = 500.0
        self.log_retention_var = tk.StringVar(value=str(int(self.cfg.get("log_retention_days") or 30)))
        self.log_auto_clean_var = tk.BooleanVar(value=bool(self.cfg.get("log_auto_clean", True)))
        self.shot_retention_var = tk.StringVar(value=str(int(self.cfg.get("shot_retention_days") or 7)))
        self.fail_shot_retention_var = tk.StringVar(
            value=str(int(self.cfg.get("fail_shot_retention_days") or 30)))
        # 列表截图 OCR 核对：默认只内存识别不落盘；开启后才保留核对截图（7天，随清理缓存删除）
        self.keep_verify_shot_var = tk.BooleanVar(value=bool(self.cfg.get("keep_verify_screenshots", False)))
        self.keep_recent_runs_var = tk.StringVar(value=str(int(self.cfg.get("keep_recent_runs") or 0)))
        self.auto_archive_var = tk.BooleanVar(value=bool(self.cfg.get("auto_archive_before_delete", True)))
        self.cache_limit_var = tk.StringVar(
            value=f"{float(self.cfg.get('cache_limit_mb') or 500):g}")
        # ---- 自动建档分类（POY/FDY 可配置映射，默认 POY）----
        _ac = dict(self.cfg.get("auto_archive_category") or {})
        self.archive_default_var = tk.StringVar(
            value=str(_ac.get("default_subclass") or "POY").strip().upper() or "POY")
        self._archive_rules_init = str(
            _ac.get("rules_text") or "规格=FDY -> FDY\n备注=FDY -> FDY")
        self.archive_rules_text = None
        # ---- 品牌白名单 / 备注词库（可在设置页维护）----
        self._brand_wl_init = "\n".join(self.cfg.get("brand_whitelist") or [])
        self._brand_remark_init = "\n".join(self.cfg.get("brand_remark_keywords") or [])
        self.brand_whitelist_text = None
        self.brand_remark_text = None
        self.cache_usage_var = tk.StringVar(value="缓存占用：计算中…")
        self.cache_usage_lbl = None
        self._run_id = ""
        self._last_auto_clean = 0.0
        # ---- 云端报表自动同步（匿名下载最新副本到 data/cloud_cache/）----
        self._cloud_sync_busy = False
        self._cloud_next_check = 0.0
        self._cloud_last_warn_key = ""
        self._cloud_last_ok_key = ""
        self.error_export_dir_var = tk.StringVar(
            value=str(self.cfg.get("error_export_dir") or os.path.join(HERE, "_poc_data", "error_exports")))
        try:
            if self._log_manager is not None:
                self._run_id = self._log_manager.begin_run()
        except Exception:
            pass

        self._build_ui()
        self._load_path_default()
        self._unpin_self()
        # 启动自动连接 POC 延后到「断点续跑」检查完成之后，避免和续跑弹窗抢 POC 前台/点击打断
        self._pending_startup_annotate = False
        self._resume_dialog = None
        # 启动只读本地 Excel 报表：不自动连接/切换/读取 POC（除非用户显式勾选「启动后自动连接 POC」）
        self.root.after(200, lambda: self.read_list(trigger="startup"))
        self.root.after(700, self._auto_load_balance)
        self.root.after(2000, self._auto_tick)
        # 启动维护：自动清理超过 N 天的旧日志 + 检查上次未完成的断点任务
        self.root.after(1800, self._startup_log_maintenance)
        self.root.after(2600, self._check_resume_tasks)
        self.root.after(1200, self._refresh_cache_usage)
        self.root.after(1500, self._cache_tick)
        # 日志控制浮窗（独立进程）+ 桥接线程；关闭主窗口时自动关闭浮窗
        try:
            self.root.protocol("WM_DELETE_WINDOW", self._on_app_close)
        except Exception:
            pass
        try:
            self._init_float_window()
        except Exception as _e:
            try:
                self._log(f"[浮窗] 初始化失败（不影响主程序）：{type(_e).__name__}: {_e}")
            except Exception:
                pass

    def _unpin_self(self):
        """确保助手窗口不被置顶：正常叠放，可以被 POC/WPS 等其他窗口盖住。"""
        try:
            self.root.attributes("-topmost", False)
        except Exception:
            pass
        try:
            import ctypes
            import win32con
            import win32gui
            self.root.update_idletasks()
            hwnd = int(self.root.winfo_id())
            # Tk 的 winfo_id 是内部窗口，置顶标记挂在顶层窗口上
            try:
                hwnd = ctypes.windll.user32.GetParent(hwnd) or hwnd
            except Exception:
                pass
            win32gui.SetWindowPos(
                hwnd, win32con.HWND_NOTOPMOST, 0, 0, 0, 0,
                win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_SHOWWINDOW)
        except Exception:
            pass

# ---------- 界面（ttkbootstrap 浅色主题外壳：左侧导航 + 顶部数据源栏 + 右侧卡片内容区 + 底部状态栏） ----------
    def _build_ui(self):
        if _tb is not None:
            try:
                if isinstance(self.root, _tb.Window):
                    self.root._uik_bootstrap = True
            except Exception:
                pass
        uik.setup_styles(self.root)
        try:
            self.root.geometry("1500x960")
            self.root.minsize(1280, 820)
        except Exception:
            pass
        # 动态指标 / 状态栏变量（全部绑定真实业务数据，绝不写示例值）
        self.metric_count_var = tk.StringVar(value="—")
        self.metric_pieces_var = tk.StringVar(value="—")
        self.metric_weight_var = tk.StringVar(value="—")
        self.metric_diff_var = tk.StringVar(value="—")
        self.metric_count_sub_var = tk.StringVar(value="尚未读取")
        self.metric_pieces_sub_var = tk.StringVar(value="含采购入库 + 调拨转入")
        self.metric_weight_sub_var = tk.StringVar(value="按报表重量合计")
        self.metric_diff_sub_var = tk.StringVar(value="等待 POC 合计核对")
        self.detail_count_var = tk.StringVar(value="0 条记录")
        self.poc_status_var = tk.StringVar(value="POC 未连接")
        self.status_dir_var = tk.StringVar(value="当前方向：—")
        self.status_date_var = tk.StringVar(value="业务日期：—")
        self.cache_status_var = tk.StringVar(value="缓存占用：计算中…")
        self.top_sync_var = tk.StringVar(value="云端同步：检查中…")
        self.cloud_sync_info_var = tk.StringVar(value="云端同步：检查中…")
        self.log_preview_var = tk.StringVar(value="暂无日志")
        self.log_expanded = False
        self.opt_open = False
        self._poc_live_connected = False
        self._toast = None

        main = tk.Frame(self.root, bg=uik.BG)
        main.pack(fill="both", expand=True)

        status = tk.Frame(self.root, bg=uik.CARD, height=30)
        status.pack(side="bottom", fill="x")
        status.pack_propagate(False)
        tk.Frame(self.root, bg=uik.BORDER, height=1).pack(side="bottom", fill="x")
        self._build_statusbar(status)

        # 左侧导航
        self.nav_items = {}
        self.pages = {}
        self.current_page = None
        nav = tk.Frame(main, bg=uik.CARD, width=220)
        nav.pack(side="left", fill="y")
        nav.pack_propagate(False)
        tk.Frame(main, bg=uik.BORDER, width=1).pack(side="left", fill="y")
        self._build_nav(nav)

        # 右侧：数据源栏 + 滚动内容区 + 底部折叠日志条
        right = tk.Frame(main, bg=uik.BG)
        right.pack(side="left", fill="both", expand=True)
        topbar = tk.Frame(right, bg=uik.CARD, height=64)
        topbar.pack(fill="x")
        topbar.pack_propagate(False)
        self._build_topbar(topbar)
        tk.Frame(right, bg=uik.BORDER, height=1).pack(fill="x")

        logwrap = tk.Frame(right, bg=uik.BG)
        logwrap.pack(side="bottom", fill="x", padx=18, pady=(0, 8))
        self._build_logbar(logwrap)

        self.scroll = uik.ScrollArea(right, bg=uik.BG)
        self.scroll.pack(fill="both", expand=True, padx=18, pady=(12, 8))
        self.content = self.scroll.inner

        # 页面容器（不再用 ttk.Notebook；保留 tab_* 属性名兼容既有逻辑）
        self.nb = None
        for key in ("entry", "balance", "weight", "request", "auto", "settings"):
            fr = tk.Frame(self.content, bg=uik.BG)
            self.pages[key] = fr
        self.tab_list = self.pages["entry"]
        self.tab_bal = self.pages["balance"]
        self.tab_fix = self.pages["weight"]
        self.tab_req = self.pages["request"]
        self.tab_auto = self.pages["auto"]
        self.tab_set = self.pages["settings"]

        self._build_list_tab(self.tab_list)
        self._build_balance_tab(self.tab_bal)
        self._build_fix_tab(self.tab_fix)
        self._build_req_tab(self.tab_req)
        self._build_auto_tab(self.tab_auto)
        self._build_settings_tab(self.tab_set)
        self.show_page("entry")
        self._update_cloud_badges()
        self._update_status_bar()

    # ---------------- 外壳：导航 / 顶栏 / 状态栏 / 日志条 ----------------
    def _build_nav(self, nav):
        brand = tk.Frame(nav, bg=uik.CARD, height=66)
        brand.pack(fill="x")
        brand.pack_propagate(False)
        logo = tk.Canvas(brand, width=36, height=36, bg=uik.CARD, highlightthickness=0)
        uik.round_rect(logo, 1, 1, 35, 35, 10, fill=uik.PRIMARY, outline=uik.PRIMARY)
        logo.create_text(18, 18, text="P", fill="#FFFFFF", font=uik.F(15, "bold"))
        logo.pack(side="left", padx=(16, 10), pady=15)
        bt = tk.Frame(brand, bg=uik.CARD)
        bt.pack(side="left")
        tk.Label(bt, text="POC 出入库助手", bg=uik.CARD, fg=uik.TEXT,
                 font=uik.F(11, "bold")).pack(anchor="w")
        tk.Label(bt, text="本地版", bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8)).pack(
            anchor="w", pady=(2, 0))
        tk.Frame(nav, bg=uik.BORDER_SOFT, height=1).pack(fill="x", padx=14, pady=(0, 8))

        items = [
            ("entry", "⇄", "出入库录入"),
            ("balance", "▤", "结存对账"),
            ("weight", "⚖", "定重校验"),
            ("request", "▥", "申请单核对"),
            ("auto", "⚡", "一键自动化"),
        ]
        for key, icon, label in items:
            self._nav_row(nav, key, icon, label)

        bottom = tk.Frame(nav, bg=uik.CARD)
        bottom.pack(side="bottom", fill="x", pady=(0, 10))
        info = tk.Frame(bottom, bg="#F8FAFC", highlightthickness=1,
                        highlightbackground=uik.BORDER_SOFT)
        info.pack(fill="x", padx=12, pady=(0, 8))
        tk.Label(info, text="云端同步", bg="#F8FAFC", fg=uik.MUTED, font=uik.F(8)).pack(
            anchor="w", padx=10, pady=(8, 0))
        row = tk.Frame(info, bg="#F8FAFC")
        row.pack(fill="x", padx=10, pady=(3, 8))
        self.nav_cloud_dot = tk.Canvas(row, width=8, height=8, bg="#F8FAFC",
                                       highlightthickness=0)
        self._nav_cloud_oval = self.nav_cloud_dot.create_oval(1, 1, 7, 7, fill=uik.SUBTLE,
                                                              outline="")
        self.nav_cloud_dot.pack(side="left", pady=4)
        self.nav_cloud_lbl = tk.Label(row, textvariable=self.cloud_sync_info_var, bg="#F8FAFC",
                                      fg=uik.MUTED, font=uik.F(8))
        self.nav_cloud_lbl.pack(side="left", padx=(5, 0))
        tk.Frame(bottom, bg=uik.BORDER_SOFT, height=1).pack(fill="x", padx=14, pady=(0, 6))
        self._nav_row(bottom, "settings", "⚙", "设置")

    def _nav_row(self, parent, key, icon, label):
        row = tk.Frame(parent, bg=uik.CARD, height=44, cursor="hand2")
        row.pack(fill="x", padx=12, pady=2)
        row.pack_propagate(False)
        bar = tk.Frame(row, bg=uik.CARD, width=3)
        bar.pack(side="left", fill="y")
        ic = tk.Label(row, text=icon, bg=uik.CARD, fg=uik.MUTED, font=uik.F(12), width=2)
        ic.pack(side="left", padx=(8, 4))
        lb = tk.Label(row, text=label, bg=uik.CARD, fg="#475569", font=uik.F(10))
        lb.pack(side="left")
        for w in (row, bar, ic, lb):
            w.bind("<Button-1>", lambda e, k=key: self.show_page(k))
        self.nav_items[key] = (row, bar, ic, lb)

    def show_page(self, key):
        if key not in self.pages:
            return
        for k, frame in self.pages.items():
            try:
                frame.pack_forget()
            except Exception:
                pass
        self.pages[key].pack(fill="both", expand=True)
        self.current_page = key
        for k, (row, bar, ic, lb) in self.nav_items.items():
            if k == key:
                row.configure(bg=uik.PRIMARY_SOFT)
                bar.configure(bg=uik.PRIMARY)
                ic.configure(bg=uik.PRIMARY_SOFT, fg=uik.PRIMARY)
                lb.configure(bg=uik.PRIMARY_SOFT, fg=uik.PRIMARY, font=uik.F(10, "bold"))
            else:
                row.configure(bg=uik.CARD)
                bar.configure(bg=uik.CARD)
                ic.configure(bg=uik.CARD, fg=uik.MUTED)
                lb.configure(bg=uik.CARD, fg="#475569", font=uik.F(10))
        try:
            self.scroll._update()
        except Exception:
            pass

    def _build_topbar(self, bar):
        inner = tk.Frame(bar, bg=uik.CARD)
        inner.pack(fill="both", expand=True, padx=18)
        tk.Label(inner, text="数据源", bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(
            side="left", padx=(0, 8))
        path_box = tk.Frame(inner, bg=uik.INPUT_BG, highlightthickness=1,
                            highlightbackground=uik.BORDER, highlightcolor=uik.PRIMARY)
        path_box.pack(side="left", pady=14, fill="x", expand=True)
        tk.Label(path_box, text="📁", bg=uik.INPUT_BG, fg=uik.MUTED, font=uik.F(10)).pack(
            side="left", padx=(9, 5))
        self.path_var = tk.StringVar()
        path_e = tk.Entry(path_box, textvariable=self.path_var, font=uik.F(10),
                          bg=uik.INPUT_BG, fg=uik.TEXT, relief="flat", bd=0,
                          highlightthickness=0, width=30, insertbackground=uik.TEXT)
        path_e.pack(side="left", fill="x", expand=True, padx=(0, 8), ipady=6)
        for txt, cmd in (("选文件…", self._browse), ("选目录…", self._browse_dir),
                         ("刷新最新表", self._pull_cloud)):
            b = uik.make_button(inner, txt, "secondary.Outline", cmd)
            b.pack(side="left", padx=(6, 0), pady=15)
        tk.Frame(inner, bg=uik.BORDER, width=1, height=26).pack(side="left", padx=12, pady=19)
        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(inner, textvariable=self.sheet_var, width=14,
                                        state="readonly", font=uik.F(10))
        self.sheet_combo.pack(side="left", pady=16)
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_sheet_manual)
        sync = tk.Frame(inner, bg=uik.SUCCESS_SOFT)
        sync.pack(side="right", pady=17)
        self.top_sync_dot = tk.Canvas(sync, width=8, height=8, bg=uik.SUCCESS_SOFT,
                                      highlightthickness=0)
        self._top_sync_oval = self.top_sync_dot.create_oval(1, 1, 7, 7, fill=uik.SUBTLE,
                                                            outline="")
        self.top_sync_dot.pack(side="left", padx=(9, 4), pady=4)
        self.top_sync_lbl = tk.Label(sync, textvariable=self.top_sync_var, bg=uik.SUCCESS_SOFT,
                                     fg=uik.MUTED, font=uik.F(9, "bold"))
        self.top_sync_lbl.pack(side="left", padx=(0, 9), pady=4)

    def _build_statusbar(self, bar):
        inner = tk.Frame(bar, bg=uik.CARD)
        inner.pack(fill="both", expand=True, padx=16)
        self.poc_status_dot = tk.Canvas(inner, width=9, height=9, bg=uik.CARD,
                                        highlightthickness=0)
        self._poc_dot_oval = self.poc_status_dot.create_oval(1, 1, 8, 8, fill=uik.SUBTLE,
                                                             outline="")
        self.poc_status_dot.pack(side="left", pady=9)
        self.poc_status_lbl = tk.Label(inner, text="POC 未连接", bg=uik.CARD,
                                       fg=uik.MUTED, font=uik.F(9, "bold"))
        self.poc_status_lbl.pack(side="left", padx=(6, 0))
        tk.Frame(inner, bg=uik.BORDER, width=1, height=13).pack(side="left", padx=12)
        tk.Label(inner, textvariable=self.status_dir_var, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left")
        tk.Frame(inner, bg=uik.BORDER, width=1, height=13).pack(side="left", padx=12)
        tk.Label(inner, textvariable=self.status_date_var, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left")
        tk.Frame(inner, bg=uik.BORDER, width=1, height=13).pack(side="left", padx=12)
        self.status_cache_lbl = tk.Label(inner, textvariable=self.cache_status_var, bg=uik.CARD,
                                         fg=uik.MUTED, font=uik.F(9))
        self.status_cache_lbl.pack(side="left")
        self.status_sync_lbl = tk.Label(inner, text="", bg=uik.CARD, fg=uik.SUBTLE,
                                        font=uik.F(8))
        self.status_sync_lbl.pack(side="right")

    def _update_status_bar(self):
        """状态栏统一刷新：POC 只有真正连接成功才点亮绿点；方向/日期/缓存均取真实状态。"""
        try:
            if threading.current_thread() is not threading.main_thread():
                try:
                    self.root.after(0, self._update_status_bar)
                except Exception:
                    pass
                return
            live = bool(getattr(self, "_poc_live_connected", False)) and \
                getattr(self, "poc_state", "") == "ok"
            try:
                fill = uik.SUCCESS if live else uik.SUBTLE
                self.poc_status_dot.itemconfigure(self._poc_dot_oval, fill=fill)
                self.poc_status_lbl.configure(
                    text="POC 已连接" if live else "POC 未连接",
                    fg=(uik.SUCCESS if live else uik.MUTED))
                self.poc_status_var.set("POC 已连接" if live else "POC 未连接")
            except Exception:
                pass
            try:
                d = self.direction.get()
                self.status_dir_var.set("当前方向：" + core.DIRECTIONS.get(d, d))
            except Exception:
                pass
            try:
                self.status_date_var.set("业务日期：" + self._target_date())
            except Exception:
                self.status_date_var.set("业务日期：—")
            # 浮窗状态区：仓库 / 单据方向 / 业务日期（主线程读 tk 变量后缓存成纯字典给桥接线程）
            try:
                _dir_raw = self.direction.get()
                self._float_ctx = {
                    "warehouse": self._task_warehouse(),
                    "direction": core.DIRECTIONS.get(_dir_raw, _dir_raw),
                    "biz_date": self._target_date(),
                }
            except Exception:
                pass
            # 浮窗启动控制区用的纯字典快照（待录条数/件数/方向/仓库/日期），桥接线程只读它不碰 Tk 变量
            try:
                self._refresh_float_opts()
            except Exception:
                pass
            try:
                if hasattr(self, "status_sync_lbl"):
                    tip = str(getattr(self, "_cloud_wait_tip", "") or "")
                    if tip:
                        # 云盘等待/读表失败提示优先于「上次同步」显示在状态栏右侧
                        lvl = str(getattr(self, "_cloud_wait_level", "warn") or "warn")
                        self.status_sync_lbl.configure(
                            text=tip, fg=(uik.DANGER if lvl == "err" else "#B45309"))
                    else:
                        ov = None
                        if getattr(self, "_log_manager", None) is not None:
                            ov = self._log_manager.cache_overview(run_id=self._run_id or None)
                        self.status_sync_lbl.configure(
                            text=(f"上次同步 {ov.get('newest', '')}" if ov and ov.get("newest") else ""),
                            fg=uik.SUBTLE)
            except Exception:
                pass
        except Exception:
            pass

    def _set_cloud_wait_tip(self, text: str, level: str = "warn"):
        """状态栏提示（不弹框）：『等待云盘下载完成…』/ 读表失败原因；空串=清除恢复「上次同步」。"""
        self._cloud_wait_tip = str(text or "")
        self._cloud_wait_level = str(level or "warn")

        def _apply():
            try:
                lbl = getattr(self, "status_sync_lbl", None)
                if lbl is None:
                    return
                if self._cloud_wait_tip:
                    lbl.configure(text=self._cloud_wait_tip,
                                  fg=(uik.DANGER if self._cloud_wait_level == "err" else "#B45309"))
                else:
                    self._update_status_bar()
            except Exception:
                pass
        if threading.current_thread() is threading.main_thread():
            _apply()
        else:
            try:
                self.root.after(0, _apply)
            except Exception:
                pass

    def _update_cloud_badges(self):
        """导航与顶栏的云端同步徽标：只显示真实云端缓存 meta，不写示例版本号。"""
        try:
            meta = None
            if hasattr(core, "cloud_cache_meta"):
                meta = core.cloud_cache_meta()
        except Exception:
            meta = None
        if isinstance(meta, dict) and meta.get("fver"):
            fver = meta.get("fver")
            top = f"云端已缓存 · fver {fver}"
            nav = f"fver {fver} · 已缓存"
            color = uik.SUCCESS
            bg = uik.SUCCESS_SOFT
        else:
            top = "云端未同步"
            nav = "未同步"
            color = uik.MUTED
            bg = "#F8FAFC"
        try:
            self.top_sync_var.set(top)
            self.cloud_sync_info_var.set(nav)
            self.top_sync_lbl.configure(bg=bg, fg=color)
            self.top_sync_dot.configure(bg=bg)
            self.top_sync_dot.itemconfigure(self._top_sync_oval, fill=color)
            self.nav_cloud_lbl.configure(fg=color)
            self.nav_cloud_dot.itemconfigure(self._nav_cloud_oval, fill=color)
        except Exception:
            pass

    def _log_tool(self, parent, icon, text, command):
        """日志栏小图标按钮：图标 + 精确文字按钮（保持可点击与文案可访问）。"""
        box = tk.Frame(parent, bg=uik.CARD, highlightthickness=1,
                       highlightbackground=uik.BORDER)
        box.pack(side="left", padx=3)
        ic = tk.Label(box, text=icon, bg="#F8FAFC", fg="#475569", font=uik.F(9))
        ic.pack(side="left", padx=(6, 0), ipady=2)
        b = tk.Button(box, text=text, font=uik.F(9), bg="#F8FAFC", fg="#475569",
                      relief="flat", bd=0, highlightthickness=0, cursor="hand2",
                      activebackground="#EFF6FF", command=command)
        b.pack(side="left", padx=(2, 6), ipady=2)
        for w in (box, ic):
            w.bind("<Button-1>", lambda e, c=command: c())
        return b

    def _build_logbar(self, wrap):
        card = uik.Card(wrap, padx=14, pady=7, radius=10)
        card.pack(fill="x")
        self.log_card = card
        top = tk.Frame(card.inner, bg=uik.CARD)
        top.pack(fill="x")
        tk.Label(top, text="日志", bg=uik.CARD, fg=uik.TEXT, font=uik.F(10, "bold")).pack(
            side="left")
        dot = tk.Canvas(top, width=7, height=7, bg=uik.CARD, highlightthickness=0)
        dot.create_oval(1, 1, 6, 6, fill=uik.SUCCESS, outline="")
        dot.pack(side="left", padx=(8, 5))
        # 先固定右侧工具按钮，再让日志预览占满剩余宽度，避免按钮被挤出裁剪
        btns = tk.Frame(top, bg=uik.CARD)
        btns.pack(side="right")
        self._log_tool(btns, "📄", "打开日志", self._on_open_log)
        self._log_tool(btns, "🧹", "清理日志", self._on_clear_logs)
        self._log_tool(btns, "🗑", "清理缓存", self._open_clean_cache_dialog)
        self._log_tool(btns, "📦", "导出本次错误", self._on_export_errors)
        self._log_tool(btns, "📁", "打开缓存目录", self._on_open_cache_dir)
        self.log_toggle_btn = tk.Button(btns, text="▴", font=uik.F(9), bg=uik.CARD,
                                        fg=uik.MUTED, relief="flat", bd=0, cursor="hand2",
                                        width=2, activebackground="#F1F5F9",
                                        command=self._toggle_log_panel)
        self.log_toggle_btn.pack(side="left", padx=(4, 0))
        tk.Label(top, textvariable=self.log_preview_var, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9), anchor="w").pack(side="left", fill="x", expand=True, padx=(6, 8))

        self.log_body = tk.Frame(card.inner, bg="#F8FAFC", highlightthickness=1,
                                 highlightbackground=uik.BORDER_SOFT)
        logrow = tk.Frame(self.log_body, bg="#F8FAFC")
        logrow.pack(fill="both", expand=True, padx=6, pady=6)
        self.log = tk.Text(logrow, height=8, wrap="word", state="disabled",
                           font=(uik.MONO, 9), bg="#F8FAFC", fg="#475569",
                           relief="flat", bd=0)
        log_ysb = ttk.Scrollbar(logrow, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=log_ysb.set)
        self.log.pack(side="left", fill="both", expand=True)
        log_ysb.pack(side="right", fill="y")
        # 旧代码引用：POC 忙碌等待进度 / 缓存明细 / 暂停摘要（放在日志条下方，始终可读）
        self.poc_health_lbl = tk.Label(card.inner, textvariable=self.poc_health_var,
                                       bg=uik.CARD, fg="#b35c00",
                                       font=uik.F(9, "bold"), anchor="w")
        self.poc_health_lbl.pack(fill="x", pady=(4, 0))

    def _toggle_log_panel(self):
        self.log_expanded = not self.log_expanded
        if self.log_expanded:
            self.log_body.pack(fill="x", pady=(7, 0))
            self.log_toggle_btn.configure(text="▾")
        else:
            self.log_body.pack_forget()
            self.log_toggle_btn.configure(text="▴")
        try:
            self.log_card._on_inner_cfg()
            self.scroll._update()
        except Exception:
            pass
    # ===== 页签六：助手设置 =====
# ===== 页签六：助手设置 =====
    def _build_settings_tab(self, parent):
        _, right = uik.make_page_header(
            parent, "设置", "参数仅保存在本机 · 保存后下次启动沿用")
        uik.make_button(right, "保存设置", "primary",
                        self._save_assistant_settings).pack(side="right", padx=(8, 0), pady=4)
        uik.make_button(right, "打开缓存目录", "secondary.Outline",
                        self._on_open_cache_dir).pack(side="right", padx=(8, 0), pady=4)

        grid = tk.Frame(parent, bg=uik.BG)
        grid.pack(fill="both", expand=True)
        grid.grid_columnconfigure(0, weight=1, uniform="set")
        grid.grid_columnconfigure(1, weight=1, uniform="set")

        def card_at(r, c, title, desc, colspan=1, padx=(0, 0)):
            card = uik.Card(grid, padx=16, pady=12)
            card.grid(row=r, column=c, columnspan=colspan, sticky="nsew", padx=padx, pady=(0, 12))
            uik.card_title(card, title, desc)
            return card

        def combo_field(body, label, var, values, row, col, padx=(0, 12)):
            wrap = tk.Frame(body, bg=uik.CARD)
            wrap.grid(row=row, column=col, sticky="ew", padx=padx, pady=(0, 10))
            top = tk.Frame(wrap, bg=uik.CARD)
            top.pack(fill="x", pady=(0, 4))
            tk.Label(top, text=label, bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(side="left")
            tk.Label(top, text="须与 POC 下拉框名称完全一致", bg=uik.CARD, fg=uik.WARNING,
                     font=uik.F(8)).pack(side="left", padx=(8, 0))
            cb = ttk.Combobox(wrap, textvariable=var, values=values, width=30,
                              state="normal", font=uik.F(10))
            cb.pack(fill="x", ipady=3)
            return wrap, cb

        # ① 默认表头
        c1 = card_at(0, 0, "默认表头", "新开单据自动带入的表头字段", padx=(0, 6))
        body1 = tk.Frame(c1.inner, bg=uik.CARD)
        body1.pack(fill="x")
        body1.grid_columnconfigure(0, weight=1)
        body1.grid_columnconfigure(1, weight=1)
        _, self.out_operator_combo = combo_field(
            body1, "操作人", self.out_operator_var,
            ["玻璃厂生产公用", "华恒生产部", "抱古生产部"], row=0, col=0)
        _, self.out_receiver_combo = combo_field(
            body1, "领用人", self.out_receiver_var,
            ["华恒生产部", "抱古生产部", "华恒（玻璃厂）"], row=0, col=1, padx=(0, 0))
        tk.Label(c1.inner,
                 text="可下拉选，也可直接输入；保存前会校验仓库/领用部门/操作人/领用人/出库类型/日期，任一为空禁止保存。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=520,
                 justify="left").pack(anchor="w", pady=(0, 2))

        # ② 拆单安全
        c2 = card_at(0, 1, "拆单安全", "控制单张单据行数与开单前查重", padx=(6, 0))
        body2 = tk.Frame(c2.inner, bg=uik.CARD)
        body2.pack(fill="x")
        body2.grid_columnconfigure(0, weight=1)
        uik.var_field_block(body2, "单张出库单明细行数上限", self.max_rows_var, unit="条",
                            row=0, col=0, step=1, decimals=0, width=8, padx=(0, 0))
        tk.Label(c2.inner,
                 text="超出自动拆成多张单，每张单都自动带全操作人/领用人等表头；POC 单张行数上限变小时改这里。\n"
                      "开单前仍按同批号同方向查重：已有单据直接跳过，不重复开单。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=520,
                 justify="left").pack(anchor="w")

        # ③ 自适应调速
        c3 = card_at(1, 0, "自适应调速", "连续成功按步长收窄，失败立即加大一档；校验/回读永不压缩",
                     padx=(0, 6))
        body3 = tk.Frame(c3.inner, bg=uik.CARD)
        body3.pack(fill="x")
        body3.grid_columnconfigure(0, weight=1)
        body3.grid_columnconfigure(1, weight=1)
        for lab, var, step, row, col, padx in [
            ("最小间隔", self.tune_floor_var, 0.05, 0, 0, (0, 12)),
            ("最大间隔", self.tune_cap_var, 0.1, 0, 1, (0, 0)),
            ("提速步长", self.tune_step_var, 0.01, 1, 0, (0, 12)),
            ("失败加大一档", self.tune_upstep_var, 0.05, 1, 1, (0, 0)),
        ]:
            uik.var_field_block(body3, lab, var, unit="s", row=row, col=col, step=step,
                                decimals=2, width=8, padx=padx)
        tk.Label(c3.inner,
                 text="默认 最小0.30 / 最大3.00 / 步长0.05 / 失败+0.20；冷启动用保守默认值，跑顺后自动收窄并记住每步成功率与稳定控件定位方式。\n"
                      "预演模式（只填不保存）自动切到独立档位 0.10~0.30 秒，不污染正式模式的自适应结果；明细按控件接口行索引写入，成功只在关键节点和失败时截图。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=520,
                 justify="left").pack(anchor="w")

        # ④ POC 看门狗
        c4 = card_at(1, 1, "看门狗", "消息超时先分级探测，忙碌/加载慢进入等待恢复，不直接判死", padx=(6, 0))
        body4 = tk.Frame(c4.inner, bg=uik.CARD)
        body4.pack(fill="x")
        body4.grid_columnconfigure(0, weight=1)
        body4.grid_columnconfigure(1, weight=1)
        for lab, var, unit, step, decimals, row, col, padx in [
            ("消息超时", self.wd_msg_timeout_var, "ms", 500, 0, 0, 0, (0, 12)),
            ("忙碌等待上限", self.wd_busy_wait_var, "s", 5, 1, 0, 1, (0, 0)),
            ("探测间隔", self.wd_probe_interval_var, "s", 0.5, 1, 1, 0, (0, 12)),
            ("连续探测次数", self.wd_confirm_count_var, "次", 1, 0, 1, 1, (0, 0)),
            ("恢复重试次数", self.wd_recover_retries_var, "次", 1, 0, 2, 0, (0, 12)),
        ]:
            uik.var_field_block(body4, lab, var, unit=unit, row=row, col=col, step=step,
                                decimals=decimals, width=8, padx=padx)
        r_auto = tk.Frame(body4, bg=uik.CARD)
        r_auto.grid(row=2, column=1, sticky="ew", pady=(0, 10))
        tk.Label(r_auto, text="自动处理模态弹窗（保存确认/错误/审核警告）", bg=uik.CARD,
                 fg=uik.MUTED, font=uik.F(9)).pack(side="left")
        uik.Toggle(r_auto, self.wd_auto_dismiss_var).pack(side="right")
        r_hk = tk.Frame(body4, bg=uik.CARD)
        r_hk.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        tk.Label(r_hk, text="全局热键（F9 暂停/继续 · F10 单步 · 连按两次 Esc 急停，均可改）",
                 bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(side="left", padx=(0, 8))
        for lab, var in [("暂停/继续", self.hk_pause_var), ("单步", self.hk_step_var),
                         ("急停", self.hk_stop_var)]:
            _fr = tk.Frame(r_hk, bg=uik.CARD)
            _fr.pack(side="left", padx=(0, 12))
            tk.Label(_fr, text=lab, bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(
                side="left", padx=(0, 4))
            uik.make_entry(_fr, textvariable=var, width=10).pack(side="left")
        tk.Label(c4.inner,
                 text="默认 消息超时5000ms / 忙碌上限45秒 / 每2秒探测一次 / 连续3次才进入忙碌等待 / 恢复重试2次；"
                      "进程消失或窗口句柄失效才立即暂停，持续超上限仍无响应才判定真异常（暂停前先重新激活窗口并重连接口）。\n"
                      "预演模式会自动放宽看门狗阈值（消息超时×1.5、忙碌等待×2.5、总超时×2）；正式模式仍按上面严格阈值判定。\n"
                      "热键为系统级全局热键（运行期间任意窗口聚焦均生效）：F9 暂停/继续、F10 单步、连按两次 Esc 急停（保留断点；2 秒内连按两次才生效，单次误按不会停）。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=520,
                 justify="left").pack(anchor="w")

        # ⑤ 日志缓存
        c5 = card_at(2, 0, "日志缓存", "日志 / 截图保留周期与缓存容量上限（状态栏上限同步读取这里）",
                     colspan=2)
        body5 = tk.Frame(c5.inner, bg=uik.CARD)
        body5.pack(fill="x")
        for i in range(5):
            body5.grid_columnconfigure(i, weight=1)
        for i, (lab, var, unit, step) in enumerate([
            ("日志保留", self.log_retention_var, "天", 1),
            ("成功截图保留", self.shot_retention_var, "天", 1),
            ("失败截图保留", self.fail_shot_retention_var, "天", 1),
            ("保留最近执行", self.keep_recent_runs_var, "次", 1),
            ("缓存上限", self.cache_limit_var, "MB", 50),
        ]):
            uik.var_field_block(body5, lab, var, unit=unit, row=0, col=i, step=step,
                                decimals=0, width=7, padx=(0, 12) if i < 4 else (0, 0))
        toggles5 = tk.Frame(c5.inner, bg=uik.CARD)
        toggles5.pack(fill="x", pady=(0, 8))
        for txt, var in [("自动清理过期文件", self.log_auto_clean_var),
                         ("先归档再删", self.auto_archive_var),
                         ("保留核对截图（7天）", self.keep_verify_shot_var)]:
            r = tk.Frame(toggles5, bg=uik.CARD)
            r.pack(side="left", padx=(0, 28))
            tk.Label(r, text=txt, bg=uik.CARD, fg=uik.TEXT, font=uik.F(9)).pack(
                side="left", padx=(0, 8))
            uik.Toggle(r, var).pack(side="left")
        tk.Label(c5.inner,
                 text="只保留最近 N 次运行记录（0=不限制）；清理前先打包 zip 到 archive，确认打包成功后才删原文件。"
                      "列表核对截图默认关闭：关闭时成功核对的截图只在内存识别、不落盘，识别失败/存疑的截图才存入错误包（保留30天）；"
                      "开启「保留核对截图」后全部核对截图保存到 screenshots/verify，保留7天，随清理缓存一起删除。"
                      "界面常驻占用接近 80% 变黄、超过变红。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=1000,
                 justify="left").pack(anchor="w", pady=(0, 8))
        dirrow = tk.Frame(c5.inner, bg=uik.CARD)
        dirrow.pack(fill="x", pady=(0, 6))
        tk.Label(dirrow, text="本次错误导出目录", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 10))
        e = uik.make_entry(dirrow, textvariable=self.error_export_dir_var, width=58)
        e.pack(side="left", fill="x", expand=True, ipady=4)
        uik.make_button(dirrow, "选目录…", "secondary.Outline",
                        self._browse_error_export_dir).pack(side="left", padx=(8, 0))
        self.cache_usage_lbl = tk.Label(c5.inner, textvariable=self.cache_usage_var,
                                        bg=uik.CARD, fg="#1f6f3f", font=uik.F(8),
                                        anchor="w", justify="left")
        self.cache_usage_lbl.pack(fill="x", pady=(4, 0))

        # ⑥ 自动建档分类（POY/FDY 映射，默认 POY）
        c6 = card_at(3, 0, "自动建档分类（POY / FDY）",
                     "新建存货档案时强制分类：规格页选「原料」，档案页/明细页选「原料 → POY/FDY」，三页回读一致才允许保存",
                     colspan=2)
        body6 = tk.Frame(c6.inner, bg=uik.CARD)
        body6.pack(fill="x")
        row6 = tk.Frame(body6, bg=uik.CARD)
        row6.pack(fill="x", pady=(0, 8))
        tk.Label(row6, text="默认小类", bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(
            side="left", padx=(0, 8))
        cb6 = ttk.Combobox(row6, textvariable=self.archive_default_var, values=["POY", "FDY"],
                           width=8, state="readonly", font=uik.F(10))
        cb6.pack(side="left", padx=(0, 16), ipady=3)
        tk.Label(row6, text="FDY 匹配规则（每行一条：字段=关键字 -> POY/FDY，如 规格=FDY -> FDY）",
                 bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(side="left")
        rules_wrap = tk.Frame(body6, bg=uik.CARD)
        rules_wrap.pack(fill="x", pady=(0, 4))
        self.archive_rules_text = tk.Text(
            rules_wrap, height=3, font=uik.F(9), bg=uik.INPUT_BG, fg=uik.TEXT,
            relief="flat", bd=1, highlightthickness=0, insertbackground=uik.TEXT)
        self.archive_rules_text.insert("1.0", self._archive_rules_init)
        self.archive_rules_text.pack(fill="x", ipady=4)
        tk.Label(c6.inner,
                 text="字段可用：规格 / 备注 / 批号（对应报表字段，按包含匹配、不区分大小写）；"
                      "全部规则都不命中时使用「默认小类」，默认 POY。\n"
                      "建档时依次校验 规格配置 → 存货档案配置 → 存货明细配置："
                      "规格页存货类型=原料，档案页与明细页存货分类=原料→POY/FDY；"
                      "发现机物件/机物辅料/五金/包装等非原料分类或三页不一致时立即中止、不保存并截图报错。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=1000,
                 justify="left").pack(anchor="w")

        # ⑦ 品牌白名单 / 备注词库
        c7 = card_at(4, 0, "品牌白名单 / 备注词库",
                     "品牌格命中备注词会剥离进备注列并推断品牌；白名单=供应商映射+红组+下面列表",
                     colspan=2)
        body7 = tk.Frame(c7.inner, bg=uik.CARD)
        body7.pack(fill="x")
        body7.grid_columnconfigure(0, weight=1)
        body7.grid_columnconfigure(1, weight=1)
        _w7 = tk.Frame(body7, bg=uik.CARD)
        _w7.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        tk.Label(_w7, text="品牌白名单（每行一个，命中才直接采用；供应商映射/红组自动并入）",
                 bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(anchor="w", pady=(0, 4))
        self.brand_whitelist_text = tk.Text(
            _w7, height=5, font=uik.F(9), bg=uik.INPUT_BG, fg=uik.TEXT,
            relief="flat", bd=1, highlightthickness=0, insertbackground=uik.TEXT)
        self.brand_whitelist_text.insert("1.0", self._brand_wl_init)
        self.brand_whitelist_text.pack(fill="x", ipady=4)
        _w7r = tk.Frame(body7, bg=uik.CARD)
        _w7r.grid(row=0, column=1, sticky="ew")
        tk.Label(_w7r, text="备注词库（每行一个；默认已含 不送了/停送/停供/停/缺货/暂无/取消 等）",
                 bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(anchor="w", pady=(0, 4))
        self.brand_remark_text = tk.Text(
            _w7r, height=5, font=uik.F(9), bg=uik.INPUT_BG, fg=uik.TEXT,
            relief="flat", bd=1, highlightthickness=0, insertbackground=uik.TEXT)
        self.brand_remark_text.insert("1.0", self._brand_remark_init)
        self.brand_remark_text.pack(fill="x", ipady=4)
        tk.Label(c7.inner,
                 text="品牌格（A 列）内容只命中白名单才直接采用；命中备注词（不送了/停送/取消等）会剥离到备注列、不当作品牌，"
                      "并按其优先级推断品牌：①同批号 POC 历史品牌 ②光学特征+规格旦数接近度 ③无法唯一确定时弹候选让你选，绝不猜一个直接录。\n"
                      "命中停供/取消类的行默认「不入库-待确认」，不自动剔除也不自动开单，等你确认「改品牌照常入库」或「整行取消」；"
                      "所有剥离/推断/待确认动作都会写日志。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=1000,
                 justify="left").pack(anchor="w", pady=(8, 0))

        self.set_status_var = tk.StringVar(value="")
        tk.Label(parent, textvariable=self.set_status_var, bg=uik.BG, fg=uik.SUCCESS,
                 font=uik.F(9)).pack(anchor="w", padx=4, pady=(0, 12))
    def _browse_error_export_dir(self):
        d = filedialog.askdirectory(initialdir=self.error_export_dir_var.get() or HERE,
                                    title="选择『导出本次错误 zip』的输出目录")
        if d:
            self.error_export_dir_var.set(d)

    def _save_assistant_settings(self):
        op = self.out_operator_var.get().strip()
        rc = self.out_receiver_var.get().strip()
        if not op or not rc:
            messagebox.showwarning("提示", "操作人、领用人都不能为空。")
            return
        try:
            mr = int(float(self.max_rows_var.get().strip() or "30"))
            if mr <= 0:
                raise ValueError
        except Exception:
            messagebox.showwarning("提示", "单张行数上限必须是正整数。")
            return
        try:
            floor = float(self.tune_floor_var.get().strip() or "0.30")
            cap = float(self.tune_cap_var.get().strip() or "3.00")
            step = float(self.tune_step_var.get().strip() or "0.05")
            up_step = float(self.tune_upstep_var.get().strip() or "0.20")
            if floor < 0.05 or cap <= floor or step <= 0 or up_step <= 0:
                raise ValueError("区间不合法")
        except Exception:
            messagebox.showwarning("提示", "自适应调速参数不合法：需满足 0.05 ≤ 最小间隔 < 最大间隔，步长、失败加档 > 0。")
            return
        try:
            days = int(float(self.log_retention_var.get().strip() or "30"))
            if days < 1:
                raise ValueError
            shot_days = int(float(self.shot_retention_var.get().strip() or "7"))
            fail_days = int(float(self.fail_shot_retention_var.get().strip() or "30"))
            keep_runs = int(float(self.keep_recent_runs_var.get().strip() or "0"))
            if shot_days < 1 or fail_days < 1 or keep_runs < 0:
                raise ValueError
        except Exception:
            messagebox.showwarning("提示", "日志/截图保留天数必须是正整数；『只保留最近 N 次运行』必须是 0 或正整数。")
            return
        try:
            cache_limit = float(self.cache_limit_var.get().strip() or "500")
            if cache_limit <= 0:
                raise ValueError
        except Exception:
            messagebox.showwarning("提示", "磁盘占用上限必须是大于 0 的数字（MB）。")
            return
        default_sub = (self.archive_default_var.get() or "POY").strip().upper()
        if default_sub not in ("POY", "FDY"):
            messagebox.showwarning("提示", "自动建档默认小类只能是 POY 或 FDY。")
            return
        rules_text = ""
        try:
            rules_text = self.archive_rules_text.get("1.0", "end-1c").strip() if self.archive_rules_text else ""
            from poc_inbound_v2 import parse_archive_rules
            archive_rules, rule_errs = parse_archive_rules(rules_text)
            if rule_errs:
                messagebox.showwarning("提示", "自动建档 POY/FDY 映射规则格式不正确：\n"
                                       + "\n".join(rule_errs))
                return
        except Exception as e:
            messagebox.showwarning("提示", f"自动建档映射规则读取失败：{e}")
            return
        brand_wl = []
        brand_remark = []
        try:
            if self.brand_whitelist_text is not None:
                brand_wl = [ln.strip() for ln in self.brand_whitelist_text.get("1.0", "end-1c").splitlines()
                            if ln.strip()]
            if self.brand_remark_text is not None:
                brand_remark = [ln.strip() for ln in self.brand_remark_text.get("1.0", "end-1c").splitlines()
                                if ln.strip()]
        except Exception as e:
            messagebox.showwarning("提示", f"品牌白名单/备注词库读取失败：{e}")
            return
        try:
            wd_msg = int(float(self.wd_msg_timeout_var.get().strip() or "5000"))
            wd_busy = float(self.wd_busy_wait_var.get().strip() or "45")
            wd_intv = float(self.wd_probe_interval_var.get().strip() or "2.0")
            wd_cnt = int(float(self.wd_confirm_count_var.get().strip() or "3"))
            wd_retry = int(float(self.wd_recover_retries_var.get().strip() or "2"))
            if not (500 <= wd_msg <= 60000 and 5 <= wd_busy <= 300 and 0.2 <= wd_intv <= 10
                    and 1 <= wd_cnt <= 10 and 0 <= wd_retry <= 5):
                raise ValueError
        except Exception:
            messagebox.showwarning("提示", "看门狗参数不合法：消息超时 500~60000 毫秒；忙碌等待 5~300 秒；"
                                           "探测间隔 0.2~10 秒；连续探测 1~10 次；恢复重试 0~5 次。")
            return
        hk_pause = self.hk_pause_var.get().strip() or "F9"
        hk_step = self.hk_step_var.get().strip() or "F10"
        hk_stop = self.hk_stop_var.get().strip() or "Escape"
        try:
            import poc_runcontrol as _rc
            for _kn, _ks in (("暂停", hk_pause), ("单步", hk_step), ("急停", hk_stop)):
                _rc.parse_key(_ks)
        except Exception as _he:
            messagebox.showwarning("提示", f"热键设置不合法（{_he}）：支持 F1~F12、Esc、字母/数字，"
                                          "可加 Ctrl/Alt/Shift/Win 组合。")
            return
        fo = dict(self.cfg.get("fixed_outbound") or {})
        fo.update({"operator": op, "receiver": rc, "max_rows_per_doc": mr})
        self.cfg["fixed_outbound"] = fo
        self.cfg["adaptive_control"] = {"floor": floor, "cap": cap, "step": step, "up_step": up_step}
        self.cfg["log_retention_days"] = days
        self.cfg["log_auto_clean"] = bool(self.log_auto_clean_var.get())
        self.cfg["shot_retention_days"] = shot_days
        self.cfg["fail_shot_retention_days"] = fail_days
        self.cfg["keep_recent_runs"] = keep_runs
        self.cfg["auto_archive_before_delete"] = bool(self.auto_archive_var.get())
        self.cfg["cache_limit_mb"] = cache_limit
        self.cfg["keep_verify_screenshots"] = bool(self.keep_verify_shot_var.get())
        self.cfg["auto_archive_category"] = {
            "default_subclass": default_sub,
            "rules": archive_rules,
            "rules_text": rules_text,
        }
        self.cfg["error_export_dir"] = self.error_export_dir_var.get().strip()
        self.cfg["preview_mode"] = bool(self.preview_var.get()) if hasattr(self, "preview_var") else bool(self.cfg.get("preview_mode", False))
        self.cfg["watchdog"] = {
            "msg_timeout_ms": wd_msg, "busy_wait_sec": wd_busy, "probe_interval_sec": wd_intv,
            "confirm_count": wd_cnt, "recover_retries": wd_retry,
            "auto_dismiss_popup": bool(self.wd_auto_dismiss_var.get()),
        }
        self.cfg["hotkeys"] = {"pause": hk_pause, "step": hk_step, "stop": hk_stop}
        self.cfg["brand_whitelist"] = brand_wl
        self.cfg["brand_remark_keywords"] = brand_remark
        try:
            core.save_config(dict(self.cfg, sheet_name=""))
            if getattr(self, "run_control", None) is not None:
                try:
                    self.run_control.update_keys({"pause": hk_pause, "step": hk_step, "stop": hk_stop})
                except Exception:
                    pass
            self._refresh_hotkey_hint()
            self._set_rc_buttons(running=bool(getattr(self, "run_control", None)
                                              and self.run_control.is_active()))
            if self._adaptive_mod is not None:
                self._adaptive_mod.AdaptiveTuner().set_settings(floor=floor, cap=cap, step=step, up_step=up_step)
            self.set_status_var.set(
                f"已保存：操作人={op}，领用人={rc}，单张行数上限={mr} 条；"
                f"调速 下限={floor}s/上限={cap}s/步长={step}s/失败+{up_step}s；"
                f"看门狗 超时{wd_msg}ms/忙碌等待{wd_busy:g}s/间隔{wd_intv:g}s/连续{wd_cnt}次/恢复{wd_retry}次/"
                f"自动处理弹窗={'开' if self.cfg['watchdog']['auto_dismiss_popup'] else '关'}；"
                f"自动清理={'开' if self.cfg['log_auto_clean'] else '关'}（日志{days}天/成功截图{shot_days}天/"
                f"失败截图{fail_days}天/最近{keep_runs}次），上限{cache_limit:g}MB；"
                f"自动建档默认小类={default_sub}，POY/FDY规则{len(archive_rules)}条；"
                f"品牌白名单{len(brand_wl)}条/备注词库{len(brand_remark)}条")
            self._log(f"[助手设置] 已保存 操作人={op} 领用人={rc} 单张行数上限={mr}；"
                      f"自适应 下限={floor} 上限={cap} 步长={step} 失败加档={up_step}；"
                      f"看门狗 超时={wd_msg}ms 忙碌等待={wd_busy}s 探测间隔={wd_intv}s 连续探测={wd_cnt}次 "
                      f"恢复重试={wd_retry}次 自动处理弹窗={self.cfg['watchdog']['auto_dismiss_popup']}；"
                      f"自动清理={self.cfg['log_auto_clean']} 日志{days}天 成功截图{shot_days}天 "
                      f"失败截图{fail_days}天 保留最近{keep_runs}次 先归档={self.cfg['auto_archive_before_delete']} "
                      f"上限={cache_limit}MB 自动建档默认小类={default_sub} 映射规则={len(archive_rules)}条；"
                      f"品牌白名单={brand_wl} 备注词库={brand_remark}")
            self._refresh_cache_usage()
        except Exception as e:
            messagebox.showerror("保存失败", f"配置写入失败：{e}")

# ===== 页签一：出入库清单 =====
    def _toggle_more_panel(self):
        self.more_open = not getattr(self, "more_open", False)
        if self.more_open:
            self.more_panel.pack(fill="x", padx=12, pady=10)
            self.more_btn.configure(text="更多操作 ▴")
        else:
            self.more_panel.pack_forget()
            self.more_btn.configure(text="更多操作 ▾")
        try:
            self.scroll._update()
        except Exception:
            pass

    def _confirm_entry_approve(self):
        """『审核（高风险）』勾选二次确认（只影响界面开关确认，不改录入逻辑）。"""
        if not self.approve_var.get():
            return
        ok = messagebox.askyesno(
            "高风险操作确认",
            "开启『审核（高风险）』后，录入成功会自动尝试审核单据，界面无法撤回。\n"
            "建议默认只保存草稿，人工复核无误后再到 POC 审核。\n\n确定要开启自动审核吗？",
            parent=self.root)
        if not ok:
            self.approve_var.set(False)
        else:
            self._toast("已开启审核（高风险），请谨慎使用", "warn")

    def _toast(self, msg, kind="info"):
        try:
            uik.show_toast(self.root, msg, kind)
        except Exception:
            pass

    def _build_list_tab(self, parent):
        # 预演/审核变量提前创建：预演模式开关放在顶部『开始录入』按钮正下方
        self.preview_var = tk.BooleanVar(value=bool(self.cfg.get("preview_mode", False)))
        self.approve_var = tk.BooleanVar(value=True)
        _, right = uik.make_page_header(
            parent, "出入库录入",
            "切换方向仅本地读表；比对 / 录入时才连接 POC")
        self.run_btn = uik.make_button(right, "开始录入", "primary", self.start_run)
        self.run_btn.pack(side="right", padx=(8, 0), pady=4)
        self.mark_btn = uik.make_button(right, "比对 POC 已录", "secondary.Outline",
                                        self.annotate_poc_records)
        self.mark_btn.pack(side="right", padx=(8, 0), pady=4)
        self.more_btn = uik.make_button(right, "更多操作 ▾", "secondary.Outline",
                                        self._toggle_more_panel)
        self.more_btn.pack(side="right", padx=(8, 0), pady=4)
        # 预演模式开关：紧跟『开始录入』按钮下方，页面顶部一眼可见
        pv_bar = tk.Frame(parent, bg=uik.BG)
        pv_bar.pack(fill="x", pady=(0, 8))
        # 运行控制条：暂停/继续、单步、急停（与系统级全局热键同一入口；只在本次任务运行期间可读可点）
        rc_bar = tk.Frame(pv_bar, bg=uik.BG)
        rc_bar.pack(side="left")
        tk.Label(rc_bar, text="运行控制：", bg=uik.BG, fg=uik.MUTED,
                 font=uik.F(9, "bold")).pack(side="left", padx=(0, 6))
        self.rc_pause_btn = uik.make_button(rc_bar, "⏸ 暂停 (F9)", "secondary.Outline",
                                            lambda: self._rc_click("pause"))
        self.rc_pause_btn.pack(side="left", padx=(0, 6))
        self.rc_step_btn = uik.make_button(rc_bar, "⏭ 单步 (F10)", "secondary.Outline",
                                           lambda: self._rc_click("step"))
        self.rc_step_btn.pack(side="left", padx=(0, 6))
        self.rc_stop_btn = uik.make_button(rc_bar, "■ 急停 (Esc)", "danger",
                                           lambda: self._rc_click("stop"))
        self.rc_stop_btn.pack(side="left", padx=(0, 10))
        self.rc_hint_lbl = tk.Label(rc_bar, text="", bg=uik.BG, fg=uik.SUBTLE, font=uik.F(8))
        self.rc_hint_lbl.pack(side="left")
        self._set_rc_buttons(running=False)
        self._refresh_hotkey_hint()
        self.pv_chk = tk.Checkbutton(
            pv_bar, text="预演模式（只填不保存）", variable=self.preview_var,
            command=self._on_preview_toggle, bg=uik.BG, fg="#B45309",
            activebackground=uik.BG, activeforeground="#B45309",
            selectcolor="#FFFFFF", font=uik.F(10, "bold"), bd=0,
            highlightthickness=0, cursor="hand2")
        self.pv_chk.pack(side="right", padx=(0, 18))

        # 更多操作面板（默认收起）：重连 POC / 清理多余明细 / 导出 CSV / 读取本地清单 等
        self.more_open = False
        self.more_holder = tk.Frame(parent, bg=uik.BG)
        self.more_holder.pack(fill="x")
        self.more_panel = tk.Frame(self.more_holder, bg=uik.CARD, highlightthickness=1,
                                   highlightbackground=uik.BORDER)
        r1 = tk.Frame(self.more_panel, bg=uik.CARD)
        r1.pack(fill="x", padx=10, pady=(8, 2))
        r2 = tk.Frame(self.more_panel, bg=uik.CARD)
        r2.pack(fill="x", padx=10, pady=(0, 8))
        uik.make_button(r1, "读取清单", "secondary.Outline", self.read_list).pack(
            side="left", padx=(0, 6))
        uik.make_button(r1, "刷新（重读表）", "secondary.Outline", self.read_list).pack(
            side="left", padx=(0, 6))
        self.recon_btn = uik.make_button(r1, "重连 POC", "secondary.Outline",
                                         self.reconnect_poc)
        self.recon_btn.pack(side="left", padx=(0, 6))
        self.clean_btn = uik.make_button(r1, "清理 POC 多余明细", "secondary.Outline",
                                         self.start_clean)
        self.clean_btn.pack(side="left", padx=(0, 6))
        uik.make_button(r2, "导出核对 CSV", "secondary.Outline", self.export_csv).pack(
            side="left", padx=(0, 6))
        uik.make_button(r2, "导出本次错误", "secondary.Outline", self._on_export_errors).pack(
            side="left", padx=(0, 6))
        uik.make_button(r2, "清理缓存", "secondary.Outline",
                        self._open_clean_cache_dialog).pack(side="left", padx=(0, 6))
        uik.make_button(r2, "打开日志浮窗", "secondary.Outline",
                        self._on_open_float_window).pack(side="left", padx=(0, 6))

        # ① 单据方向（分段按钮组，不是一排圆形单选框）
        c1 = uik.Card(parent, padx=16, pady=12)
        c1.pack(fill="x", pady=(0, 12))
        h1 = tk.Frame(c1.inner, bg=uik.CARD)
        h1.pack(fill="x")
        tk.Label(h1, text="单据方向", bg=uik.CARD, fg=uik.TEXT,
                 font=uik.F(11, "bold")).pack(side="left")
        tk.Label(h1, text="切换方向只重新读取本地 Excel 清单，不连接 / 不导航 / 不查询 POC",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8)).pack(side="left", padx=(10, 0), pady=3)
        dirrow = tk.Frame(c1.inner, bg=uik.CARD)
        dirrow.pack(fill="x", pady=(9, 0))
        self.dir_seg = uik.SegmentGroup(dirrow, list(core.DIRECTIONS.items()),
                                        self.direction, self._on_dir_change,
                                        radios=self._dir_radios)
        self.dir_seg.pack(side="left")
        self.dir_loading_lbl = tk.Label(dirrow, textvariable=self._dir_switch_loading_var,
                                        bg=uik.CARD, fg=uik.PRIMARY, font=uik.F(9, "bold"))
        self.dir_loading_lbl.pack(side="left", padx=12)
        recwrap = tk.Frame(dirrow, bg=uik.CARD)
        recwrap.pack(side="right")
        tk.Label(recwrap, text="录入类型:", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 6))
        self.record_combo = ttk.Combobox(recwrap, textvariable=self.record_dir, width=17,
                                         state="readonly", values=list(RECORD_TYPES.keys()),
                                         font=uik.F(10))
        self.record_combo.pack(side="left")
        self.record_combo.bind("<<ComboboxSelected>>", self._on_record_dir_change)

        # ② 汇总指标（数字卡片；差异数与下方 POC 合计核对共用同一口径）
        _, self._metric_widgets = uik.metric_row(parent, [
            {"title": "条数", "var": self.metric_count_var, "unit": "条",
             "sub_var": self.metric_count_sub_var, "accent": uik.PRIMARY},
            {"title": "总件数", "var": self.metric_pieces_var, "unit": "件",
             "sub_var": self.metric_pieces_sub_var, "accent": uik.PRIMARY},
            {"title": "总重量", "var": self.metric_weight_var, "unit": "kg",
             "sub_var": self.metric_weight_sub_var, "accent": uik.SUCCESS},
            {"title": "差异数", "var": self.metric_diff_var, "unit": "项",
             "sub_var": self.metric_diff_sub_var, "accent": uik.SUCCESS},
        ])

        # ③ 明细表格
        c3 = uik.Card(parent, padx=16, pady=12)
        c3.pack(fill="x", pady=(0, 12))
        h3 = tk.Frame(c3.inner, bg=uik.CARD)
        h3.pack(fill="x", pady=(0, 6))
        tk.Label(h3, text="出入库明细", bg=uik.CARD, fg=uik.TEXT,
                 font=uik.F(11, "bold")).pack(side="left")
        self.stat_var = tk.StringVar(value="尚未读取")
        tk.Label(h3, textvariable=self.stat_var, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(10, 0), pady=3)
        self.detail_count_lbl = uik.Pill(h3, "0 条记录", fg="#475569", bg="#F1F5F9",
                                         parent_bg=uik.CARD)
        self.detail_count_lbl.pack(side="right")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self._render())
        search_box = tk.Frame(h3, bg=uik.INPUT_BG, highlightthickness=1,
                              highlightbackground=uik.BORDER, highlightcolor=uik.PRIMARY)
        search_box.pack(side="right", padx=(0, 8))
        tk.Label(search_box, text="🔍", bg=uik.INPUT_BG, fg=uik.MUTED,
                 font=uik.F(8)).pack(side="left", padx=(7, 3))
        tk.Entry(search_box, textvariable=self.search_var, font=uik.F(9), bg=uik.INPUT_BG,
                 fg=uik.TEXT, relief="flat", bd=0, highlightthickness=0, width=20,
                 insertbackground=uik.TEXT).pack(side="left", padx=(0, 6), ipady=4)

        h3b = tk.Frame(c3.inner, bg=uik.CARD)
        h3b.pack(fill="x", pady=(0, 8))
        self.group_var = tk.StringVar()
        tk.Label(h3b, textvariable=self.group_var, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left")
        self.stale_var = tk.StringVar(value="")
        self.stale_lbl = tk.Label(h3b, textvariable=self.stale_var, bg=uik.CARD,
                                  fg="#b00000", font=uik.F(9))
        self.stale_lbl.pack(side="left", padx=10)
        ttk.Checkbutton(h3b, text="自动刷新（仅本地）", variable=self.auto_var).pack(
            side="right", padx=(8, 0))
        tk.Label(h3b, text="间隔(秒):", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="right", padx=(6, 2))
        self.interval_combo = ttk.Combobox(h3b, values=["10", "15", "30"], width=4,
                                           state="readonly", font=uik.F(9))
        self.interval_combo.set(str(self.auto_interval))
        self.interval_combo.pack(side="right")
        self.interval_combo.bind("<<ComboboxSelected>>", self._on_interval_change)
        self.order_btn = uik.make_button(h3b, "⇅ 出库在上", "secondary.Outline",
                                         self._toggle_order)
        self.order_btn.pack(side="right", padx=(0, 12))

        listf = tk.Frame(c3.inner, bg=uik.CARD)
        listf.pack(fill="both", expand=True)
        cols = ("row", "brand", "spec", "grade", "batch", "pieces", "weight",
                "status", "remark", "owner")
        self.tree = ttk.Treeview(listf, columns=cols, show="tree headings", height=7)
        heads = {"row": "行", "brand": "品牌", "spec": "规格", "grade": "等级", "batch": "批号",
                 "pieces": "件数", "weight": "重量", "status": "状态", "remark": "备注",
                 "owner": "归属"}
        defaults = {"row": 50, "brand": 85, "spec": 90, "grade": 50, "batch": 150,
                    "pieces": 65, "weight": 90, "status": 75, "remark": 150, "owner": 130}
        saved_w = self.cfg.get("col_widths", {}) or {}
        widths = dict(defaults)
        for k, v in saved_w.items():
            try:
                widths[k] = max(40, int(v))
            except (TypeError, ValueError):
                pass
        for c in cols:
            self.tree.heading(c, text=heads[c])
            if c in ("pieces", "weight"):
                anchor = "e"
            elif c in ("row", "grade"):
                anchor = "center"
            else:
                anchor = "w"
            self.tree.column(c, width=widths[c], anchor=anchor)
        self.tree.column("#0", width=220, minwidth=120, anchor="w")
        self.tree.tag_configure("block", background="#EEF2F7", foreground="#1E3A5F",
                                font=uik.F(10, "bold"))
        self.tree.tag_configure("zebra_even", background=uik.CARD)
        self.tree.tag_configure("zebra_odd", background=uik.ROW_ALT)
        self.tree.tag_configure("rec_new", foreground=uik.SUCCESS)
        self.tree.tag_configure("rec_ok", foreground=uik.MUTED)
        self.tree.tag_configure("rec_ok_pd", foreground="#2563EB")
        self.tree.tag_configure("rec_warn", foreground=uik.WARNING)
        self.tree.tag_configure("rec_exc", foreground=uik.DANGER, font=uik.F(10, "bold"))
        self.tree.tag_configure("rec_fail", foreground=uik.DANGER)
        self.tree.tag_configure("rec_afail", foreground="#B91C1C", background="#FEE2E2",
                                font=uik.F(10, "bold"))
        self.tree.tag_configure("rec_pend", foreground=uik.WARNING)
        ysb = ttk.Scrollbar(listf, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(listf, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscroll=ysb.set, xscroll=xsb.set)
        xsb.pack(side="bottom", fill="x")
        self.tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self.tree.bind("<ButtonRelease-1>", lambda e: self._save_col_widths())
        self._enable_copy(self.tree)

        # ④ POC 合计核对（差异红色、一致绿色；指标卡差异数取同一结果）
        c4 = uik.Card(parent, padx=16, pady=12)
        c4.pack(fill="x", pady=(0, 12))
        h4 = tk.Frame(c4.inner, bg=uik.CARD)
        h4.pack(fill="x", pady=(0, 8))
        tk.Label(h4, text="POC 合计核对", bg=uik.CARD, fg=uik.TEXT,
                 font=uik.F(11, "bold")).pack(side="left")
        tk.Label(h4, text="件数 / 重量 · 按单据类别核对", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(10, 0), pady=3)
        self.tot_ok_pill = uik.Pill(h4, "一致 0 项", fg=uik.SUCCESS, bg=uik.SUCCESS_SOFT,
                                    parent_bg=uik.CARD)
        self.tot_ok_pill.pack(side="right")
        self.tot_bad_pill = uik.Pill(h4, "差异 0 项", fg=uik.DANGER, bg=uik.DANGER_SOFT,
                                     parent_bg=uik.CARD)
        self.tot_bad_pill.pack(side="right", padx=(0, 6))
        totf = tk.Frame(c4.inner, bg=uik.CARD)
        totf.pack(fill="x")
        tcols = ("cat", "r_pcs", "p_pcs", "d_pcs", "r_wt", "p_wt", "d_wt", "status")
        self.tot_tree = ttk.Treeview(totf, columns=tcols, show="headings", height=6)
        theads = {"cat": "类别", "r_pcs": "报表件数", "p_pcs": "POC件数", "d_pcs": "件差",
                  "r_wt": "报表重量", "p_wt": "POC重量", "d_wt": "重差", "status": "核对"}
        twidths = {"cat": 130, "r_pcs": 90, "p_pcs": 90, "d_pcs": 80,
                   "r_wt": 100, "p_wt": 100, "d_wt": 90, "status": 80}
        for c in tcols:
            self.tot_tree.heading(c, text=theads[c])
            self.tot_tree.column(c, width=twidths[c],
                                 anchor="w" if c == "cat" else ("center" if c == "status" else "e"))
        self.tot_tree.tag_configure("ok", foreground=uik.SUCCESS)
        self.tot_tree.tag_configure("bad", foreground=uik.DANGER)
        self.tot_tree.tag_configure("zebra_even", background=uik.CARD)
        self.tot_tree.tag_configure("zebra_odd", background=uik.ROW_ALT)
        self.tot_tree.pack(side="left", fill="x", expand=True)

        # ⑤ 录入选项（默认折叠；点开才展开 POC 选项 + 录入选项）
        c5 = uik.Card(parent, padx=14, pady=8)
        c5.pack(fill="x")
        self.opt_card = c5
        strip = tk.Frame(c5.inner, bg=uik.CARD, cursor="hand2")
        strip.pack(fill="x")
        self.opt_chev = tk.Label(strip, text="▸", bg=uik.CARD, fg=uik.PRIMARY,
                                 font=uik.F(11, "bold"))
        self.opt_chev.pack(side="left", padx=(0, 6))
        tk.Label(strip, text="录入选项", bg=uik.CARD, fg=uik.TEXT,
                 font=uik.F(10, "bold")).pack(side="left")
        tk.Label(strip, text="  POC 选项 · 录入选项（默认折叠，点击展开）", bg=uik.CARD,
                 fg=uik.SUBTLE, font=uik.F(8)).pack(side="left", pady=3)
        tk.Label(strip, text="方向切换默认不碰 POC · 审核为高风险项", bg=uik.CARD,
                 fg=uik.MUTED, font=uik.F(8)).pack(side="right")
        for w in (strip, self.opt_chev) + tuple(strip.winfo_children()):
            w.bind("<Button-1>", lambda e: self._toggle_options())

        self.opt_body = tk.Frame(c5.inner, bg=uik.CARD)
        tk.Frame(self.opt_body, bg=uik.BORDER_SOFT, height=1).pack(fill="x", pady=(0, 8))

        def ck(parent_, text, var, command=None, fg=uik.TEXT):
            return tk.Checkbutton(parent_, text=text, variable=var, command=command,
                                  bg=uik.CARD, fg=fg, activebackground=uik.CARD,
                                  activeforeground=fg, selectcolor="#FFFFFF",
                                  font=uik.F(10), bd=0, highlightthickness=0, cursor="hand2")

        def opt_row(title, items):
            r = tk.Frame(self.opt_body, bg=uik.CARD)
            r.pack(fill="x", pady=(0, 6))
            tk.Label(r, text=title, bg=uik.CARD, fg=uik.MUTED, font=uik.F(9, "bold"),
                     width=10, anchor="w").pack(side="left")
            for item in items:
                cb = ck(r, item[0], item[1], item[2] if len(item) > 2 else None,
                        item[3] if len(item) > 3 else uik.TEXT)
                cb.pack(side="left", padx=(0, 16))
            return r

        # POC 选项（默认：启动不连 POC · 切换方向不碰 POC · 读取前自动同步日期）
        self.apply_var = tk.BooleanVar(value=True)
        self.save_var = tk.BooleanVar(value=True)
        self.match_var = tk.BooleanVar(value=True)
        opt_row("POC 选项", [
            ("启动后自动连接 POC", self.auto_connect_var, self._on_poc_opt_change),
            ("切换方向时自动打开 POC 列表", self.auto_open_list_on_dir_var,
             self._on_poc_opt_change),
            ("读取前自动同步 POC 日期", self.auto_sync_date_var, self._on_poc_opt_change),
            ("自动比对 POC", self.auto_mark_var, self._on_poc_opt_change),
        ])
        r_opt = opt_row("录入选项", [
            ("连接 POC 录入", self.apply_var),
            ("保存草稿（待审核）", self.save_var),
            ("审核（高风险）", self.approve_var, self._confirm_entry_approve, uik.WARNING),
            ("比对已有单(不新建)", self.match_var),
        ])
        tk.Label(self.opt_body,
                 text="预演模式（页面顶部开始录入下方可勾选）：完整开单/写表头/写明细/逐行回读比对后停在保存前，不点保存/审核、不生成单号，结束关闭未保存窗体并输出逐行与总计比对报告；"
                      "正式模式默认保存草稿并勾选审核，审核/清理/删除仍需二次确认。",
                 bg=uik.CARD, fg="#B45309", font=uik.F(8), wraplength=1100,
                 justify="left").pack(anchor="w", pady=(0, 2))
        tk.Label(r_opt, text="只录前 N 条(0=全部):", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(8, 4))
        self.limit_var = tk.StringVar(value="0")
        lim = tk.Entry(r_opt, textvariable=self.limit_var, width=5, font=uik.F(9),
                       bg=uik.INPUT_BG, fg=uik.TEXT, relief="flat", highlightthickness=1,
                       highlightbackground=uik.BORDER)
        lim.pack(side="left", ipady=2)
        self.auto_clean_var = tk.BooleanVar(value=False)
        ck(r_opt, "比对后自动清理", self.auto_clean_var).pack(side="left", padx=(14, 0))
        tk.Label(self.opt_body,
                 text="说明：方向切换/自动刷新只读本地 Excel，不连接、不导航、不查询 POC（不改日期/仓库）；"
                      "只有手动点『比对 POC 已录』或『开始录入』才连接 POC 并按助手业务日期同步查询（绝不用系统当天日期覆盖）。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8), wraplength=1100,
                 justify="left").pack(anchor="w", pady=(0, 2))

    def _on_preview_toggle(self):
        on = bool(self.preview_var.get())
        if on:
            self.approve_var.set(False)
        else:
            # 退出预演恢复正式模式默认：自动审核重新默认勾上
            self.approve_var.set(True)
        self.cfg["preview_mode"] = on
        try:
            self._save_cfg()
        except Exception:
            pass
        self._log("[预演模式] " + ("开启：只填不保存，不点保存/审核/不生成单号，结束后关闭未保存窗体并输出比对报告"
                                   if on else "关闭：恢复正式录入（默认保存草稿并勾选审核）"))

    def _toggle_options(self, _e=None):
        if not self.opt_open:
            self.opt_body.pack(fill="x", pady=(9, 2))
            self.opt_chev.configure(text="▾")
            self.opt_open = True
        else:
            self.opt_body.pack_forget()
            self.opt_chev.configure(text="▸")
            self.opt_open = False
        try:
            self.opt_card._on_inner_cfg()
            self.scroll._update()
        except Exception:
            pass
# ===== 页签四：一键自动化 =====
    def _build_auto_tab(self, parent):
        uik.make_page_header(
            parent, "一键自动化",
            "全流程一键闭环：读表 → 映射校验 → 清洗 → 录入 → 回读核对 → 报告")
        body = tk.Frame(parent, bg=uik.BG)
        body.pack(fill="both", expand=True)
        body.grid_columnconfigure(0, weight=3, uniform="auto")
        body.grid_columnconfigure(1, weight=2, uniform="auto")

        # 执行流程与参数
        c1 = uik.Card(body, padx=16, pady=14)
        c1.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=(0, 12))
        uik.card_title(c1, "执行流程", "选择录入类型与速度后点「一键执行」，全程无需中途点击确认")
        row1 = tk.Frame(c1.inner, bg=uik.CARD)
        row1.pack(fill="x", pady=(0, 8))
        tk.Label(row1, text="录入类型:", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 4))
        self.auto_dir = tk.StringVar(value="采购入库")
        ttk.Combobox(row1, textvariable=self.auto_dir, state="readonly",
                     values=list(RECORD_TYPES.keys()), width=18,
                     font=uik.F(10)).pack(side="left", padx=(0, 14))
        tk.Label(row1, text="速度档位:", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 4))
        speed_cb = ttk.Combobox(row1, textvariable=self.speed_var, state="readonly",
                                values=list(enh.SPEED_PRESETS.keys()), width=14,
                                font=uik.F(10))
        speed_cb.pack(side="left", padx=(0, 10))
        try:
            speed_cb.bind("<<ComboboxSelected>>", lambda e: self._on_speed_change())
        except Exception:
            pass
        self.speed_desc = tk.StringVar(
            value=enh.SPEED_PRESETS.get(self.speed_var.get(), {}).get("desc", ""))
        tk.Label(row1, textvariable=self.speed_desc, bg=uik.CARD, fg=uik.SUBTLE,
                 font=uik.F(8), wraplength=320, justify="left").pack(side="left")

        row2 = tk.Frame(c1.inner, bg=uik.CARD)
        row2.pack(fill="x", pady=(0, 12))
        self.auto_run_btn = uik.make_button(row2, "▶ 一键执行", "primary", self.one_click)
        self.auto_run_btn.pack(side="left", padx=(0, 8))
        self.auto_stop_btn = uik.make_button(row2, "■ 紧急停止", "danger", self.stop_click,
                                             state="disabled")
        self.auto_stop_btn.pack(side="left", padx=(0, 8))
        uik.make_button(row2, "仅刷新断点状态", "secondary.Outline",
                        self._refresh_ckpt).pack(side="left", padx=(0, 8))

        prog = tk.Frame(c1.inner, bg="#F8FAFC", highlightthickness=1,
                        highlightbackground=uik.BORDER_SOFT)
        prog.pack(fill="x", pady=(4, 0))
        pr = tk.Frame(prog, bg="#F8FAFC")
        pr.pack(fill="x", padx=14, pady=(12, 6))
        tk.Label(pr, text="执行进度", bg="#F8FAFC", fg=uik.MUTED,
                 font=uik.F(9, "bold")).pack(side="left")
        tk.Label(pr, textvariable=self.enh_status, bg="#F8FAFC", fg=uik.TEXT,
                 font=uik.F(10, "bold")).pack(side="right")
        self.pbar = ttk.Progressbar(prog, mode="determinate", maximum=100, value=0,
                                    style="Accent.Horizontal.TProgressbar")
        self.pbar.pack(fill="x", padx=14, pady=(0, 12))
        tk.Label(c1.inner,
                 text="随时可点「紧急停止」，已录入进度会保存为断点；续跑前会自动探测 POC 状态并处理残留弹窗。",
                 bg=uik.CARD, fg=uik.SUBTLE, font=uik.F(8)).pack(anchor="w", pady=(8, 0))

        right_col = tk.Frame(body, bg=uik.BG)
        right_col.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=(0, 12))

        # 字段智能映射
        c2 = uik.Card(right_col, padx=16, pady=14)
        c2.pack(fill="x", pady=(0, 12))
        uik.card_title(c2, "字段智能映射", "自动识别表头 ↔ 业务字段，可手工调整")
        mrow = tk.Frame(c2.inner, bg=uik.CARD)
        mrow.pack(fill="x", pady=(0, 8))
        uik.make_button(mrow, "自动识别表头", "secondary.Outline",
                        self.auto_detect_mapping).pack(side="left", padx=(0, 6))
        uik.make_button(mrow, "应用映射到配置", "secondary.Outline",
                        self.apply_mapping).pack(side="left", padx=(0, 6))
        uik.make_button(mrow, "恢复默认映射", "secondary.Outline",
                        self.reset_mapping).pack(side="left", padx=(0, 6))
        self.map_info = tk.StringVar(
            value="尚未识别；点「自动识别表头」从当前表格第 1–12 行推断。")
        tk.Label(c2.inner, textvariable=self.map_info, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9), wraplength=430, justify="left").pack(anchor="w")

        # 断点 / 日志 / 报告
        c3 = uik.Card(right_col, padx=16, pady=14)
        c3.pack(fill="both", expand=True)
        uik.card_title(c3, "断点 / 日志 / 报告", "断点文件、校验报告与缓存目录")
        frow = tk.Frame(c3.inner, bg=uik.CARD)
        frow.pack(fill="x", pady=(0, 8))
        uik.make_button(frow, "打开缓存目录", "secondary.Outline",
                        self._on_open_cache_dir).pack(side="left", padx=(0, 6))
        uik.make_button(frow, "打开校验报告目录", "secondary.Outline",
                        lambda: self._open_dir(enh.REPORT_DIR)).pack(side="left", padx=(0, 6))
        uik.make_button(frow, "打开断点目录", "secondary.Outline",
                        lambda: self._open_dir(enh.CKPT_DIR)).pack(side="left", padx=(0, 6))
        self.ckpt_info = tk.StringVar(value="断点：无")
        tk.Label(c3.inner, textvariable=self.ckpt_info, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9), wraplength=430, justify="left").pack(anchor="w")
        self._refresh_ckpt()
    def _on_speed_change(self):
        self.speed_desc.set(enh.SPEED_PRESETS.get(self.speed_var.get(), {}).get("desc", ""))

    def _open_dir(self, path):
        try:
            os.makedirs(path, exist_ok=True)
            if os.name == "nt":
                os.startfile(path)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showinfo("提示", f"无法打开目录：{e}\n路径：{path}")

    def _refresh_ckpt(self):
        src = str(self.path_var.get() or "")
        title = self.auto_dir.get()
        ck = enh.Checkpoint().open(src, title)
        self.ckpt_info.set("断点：" + ck.summary())

    def auto_detect_mapping(self):
        """从当前数据源的表格自动识别表头并给出映射建议。"""
        try:
            self._sync_cfg(save_path=False)
            ws, wb = core._load_ws(self.cfg)
            mapper = enh.HeaderMapper()
            detected = mapper.detect(ws)
            if wb is not None:
                wb.close()
            self.map_result = detected
            hr = detected.get("header_row")
            mp = detected.get("map", {})
            lines = [f"识别表头行：第 {hr} 行，置信度 {detected.get('confidence', 0)}" if hr else "未识别到表头",
                     "映射：" + "， ".join(f"{k}→{v}" for k, v in mp.items())]
            warns = detected.get("warnings", [])
            if warns:
                lines.append("告警：" + "；".join(warns))
            self.map_info.set("\n".join(lines))
            self._log("[智能映射] " + " | ".join(lines))
        except Exception as e:
            self.map_info.set(f"识别失败：{e}")
            self._log(f"[智能映射] 识别失败：{e}")

    def apply_mapping(self):
        """把识别/手工调整后的映射写回配置。"""
        mp = (self.map_result or {}).get("map", {})
        if not mp:
            messagebox.showinfo("提示", "请先点「自动识别表头」。")
            return
        warns = enh.HeaderMapper.validate(mp)
        if warns:
            if not messagebox.askyesno("映射不完整", "\n".join(warns) + "\n仍要应用吗？"):
                return
        self.cfg.setdefault("column_map", {}).update(mp)
        if (self.map_result or {}).get("header_row"):
            # 表头行 h，数据从 h+2 开始（保留一行隔开），不覆盖已有配置时更保守：仅在识别成功时更新
            self.cfg["header_row"] = self.map_result["header_row"]
            self.cfg["data_start_row"] = self.map_result["header_row"] + 2
        core.save_config(self.cfg)
        self._log(f"[智能映射] 已应用：{mp}，header_row={self.cfg.get('header_row')}，"
                  f"data_start_row={self.cfg.get('data_start_row')}")
        messagebox.showinfo("完成", "映射已保存到配置，下次读表生效。")

    def reset_mapping(self):
        mp = dict(core.DEFAULT_COLUMN_MAP) if hasattr(core, "DEFAULT_COLUMN_MAP") else {
            "brand": "A", "spec": "B", "grade": "C", "batch_no": "D",
            "in_qty_pieces": "G", "in_weight": "H", "out_qty_pieces": "I", "out_weight": "J",
            "balance_pieces": "K", "balance_weight": "L", "pack_weight": "S", "remark": "M"}
        self.cfg["column_map"] = mp
        core.save_config(self.cfg)
        self.map_result = {}
        self.map_info.set("已恢复默认列映射：" + "， ".join(f"{k}→{v}" for k, v in mp.items()))
        self._log("[智能映射] 已恢复默认列映射")

    def _entry_callback(self, rows, runner):
        """一键流程的「录入 POC」阶段：复用既有三条写单流程，但改为直接调用、收集结果。"""
        title = self.auto_dir.get()
        key, kinds = RECORD_TYPES.get(title, ("outbound", ("领用", "转出")))
        sess = runner.result.get("session") or {}
        sess_id = sess.get("session", "")
        success = failed = 0
        errors = []
        ck = enh.Checkpoint().open(str(self.path_var.get() or ""), title)
        pending = [x for x in rows if not ck.is_done(x)]
        self._log(f"[一键] 断点续传：共 {len(rows)} 条，已完成 {len(rows) - len(pending)} 条，"
                  f"待录 {len(pending)} 条。")
        if not pending:
            return {"success": 0, "failed": 0, "errors": [], "skipped": len(rows)}

        from poc_outbound import PocInboundClient, PocTransferClient, PocClient, ANCHORS
        rt = enh.speed_runtime(self.speed_var.get(), self.cfg.get("runtime", {}))
        rt["dry_run"] = False
        _pv = bool(getattr(self, "preview_var", None) and self.preview_var.get())
        rt["preview_mode"] = _pv
        rt["shot_key_only"] = True
        rt["save_document"] = False if _pv else self.save_var.get()
        rt["approve_document"] = False if _pv else bool(self.approve_var.get() and self.save_var.get())
        if _pv:
            rt["step_delay_ms"] = min(int(rt.get("step_delay_ms", 180) or 180), 40)
            rt["action_delay_ms"] = min(int(rt.get("action_delay_ms", 300) or 300), 60)
            self._log("[预演模式] 一键流程启用只填不保存：不保存、不审核、不生成单号")

        def step(item, idx, total, client, fn):
            nonlocal success, failed
            if runner.cancelled():
                raise KeyboardInterrupt("用户紧急停止")
            runner.progress.update(stage="录入 POC", index=idx, total=total,
                                   message=f"{idx}/{total} {item.get('batch_no','')}")
            self.root.after(0, lambda: self.enh_status.set(f"录入中 {idx}/{total}：{item.get('batch_no','')}"))
            self.root.after(0, lambda: self.pbar.configure(value=int(idx / max(1, total) * 100)))
            # 每条录入前确认 POC 主窗是最大化，窗口被还原成窗口化时自动拉回
            try:
                ok_max, fixed = client._ensure_main_maximized()
                if fixed:
                    self._log("  [窗口] 检测到 POC 主窗不是最大化，已自动最大化后继续录入")
            except Exception:
                pass
            try:
                fn(item, idx)
                ck.mark_done(item)
                enh.OperationLog().write_item(sess_id, item, "成功")
                success += 1
            except Exception as e:
                failed += 1
                errors.append(f"{item.get('batch_no')}: {e}")
                ck.mark_failed(item, str(e))
                enh.OperationLog().write_item(sess_id, item, "失败", str(e))
                self._log(f"  [失败] {item.get('batch_no')}: {e}")

        if key == "inbound_purchase":
            client = PocInboundClient(rt, ANCHORS, full_cfg=self.cfg)
            client.attach()
            groups = {}
            for x in pending:
                sup = (x.get("supplier") or x.get("brand") or "").strip()
                groups.setdefault(sup or "待核实", []).append(x)
            total = len(pending)
            idx = 0
            for sup, grp in groups.items():
                if runner.cancelled():
                    ck.pause("用户紧急停止")
                    break
                ok = client.open_new_inbound(sup)
                if not ok:
                    client.close_doc()
                    failed += len(grp)
                    errors.append(f"供应商 {sup} 无法开单")
                    continue
                for item in grp:
                    idx += 1
                    step(item, idx, total, client, client.enter_one_inbound)
                client.save()
                client.approve()
                client.close_doc()
        elif key == "inbound_transfer":
            client = PocTransferClient(rt, ANCHORS, full_cfg=self.cfg)
            client.attach()
            wh = (pending[0].get("warehouse") or "").strip()
            client.open_new_transfer(wh)
            total = len(pending)
            for idx, item in enumerate(pending, 1):
                step(item, idx, total, client, client.enter_one_inbound)
            client.save()
            client.approve()
            client.close_doc()
        else:
            client = PocClient(rt, ANCHORS, full_cfg=self.cfg)
            client.attach()
            try:
                client.doc_date = self._target_date()
            except Exception:
                pass
            total = len(pending)

            def _out_prog(idx, tot, item):
                if runner.cancelled():
                    raise KeyboardInterrupt("用户紧急停止")
                runner.progress.update(stage="录入 POC", index=idx, total=tot,
                                       message=f"{idx}/{tot} {item.get('batch_no','')}")
                self.root.after(0, lambda: self.enh_status.set(
                    f"录入中 {idx}/{tot}：{item.get('batch_no','')}"))
                self.root.after(0, lambda: self.pbar.configure(value=int(idx / max(1, tot) * 100)))
                try:
                    ok_max, fixed = client._ensure_main_maximized()
                    if fixed:
                        self._log("  [窗口] 检测到 POC 主窗不是最大化，已自动最大化后继续录入")
                except Exception:
                    pass

            res = self._process_outbound_docs(client, pending, tag="领用出库", progress_cb=_out_prog)
            for it in res["success"]:
                ck.mark_done(it)
                enh.OperationLog().write_item(sess_id, it, "成功")
                success += 1
            for it, why in res["failed"]:
                failed += 1
                errors.append(f"{it.get('batch_no')}: {why}")
                ck.mark_failed(it, why)
                enh.OperationLog().write_item(sess_id, it, "失败", why)
                self._log(f"  [失败] {it.get('batch_no')}: {why}")
            self._log(f"[一键] 出库共保存 {len(res['docs'])} 张单："
                      + "、".join(f"{d['doc_no'] or '(无单号)'}({d['rows']}行/{d['pieces']}件/{d['weight']}kg)"
                                 for d in res["docs"]))
        if not runner.cancelled():
            ck.complete()
        return {"success": success, "failed": failed, "errors": errors, "skipped": len(rows) - len(pending)}

    def _verify_callback(self, rows, entry, runner):
        """回读核对：优先用 POC 明细缓存比对，生成校验报告。"""
        results = []
        for item in rows:
            if runner.cancelled():
                break
            if not enh.Checkpoint().is_done(item):
                continue
            # 从 POC 明细缓存里按批号+等级找对应行
            poc_row = None
            for d in getattr(self, "poc_details", []) or []:
                if str(d.get("batch_no", "")).strip() == str(item.get("batch_no", "")).strip():
                    poc_row = d
                    break
            ok, reason = enh.VerifyReport.compare(item, poc_row)
            results.append({"item": item, "poc_qty": (poc_row or {}).get("pieces", ""),
                            "poc_weight": (poc_row or {}).get("weight", ""),
                            "ok": ok, "reason": reason, "doc_no": (poc_row or {}).get("doc_no", "")})
        return results

    def _report_callback(self, direction, verify, runner):
        path = enh.VerifyReport().build(direction, verify)
        if path:
            self._log(f"[一键] 校验报告已生成：{path}")
        return path

    def one_click(self):
        """一键执行全流程（后台线程），阶段回调串接既有能力。"""
        if self.enh_busy:
            messagebox.showinfo("提示", "已有任务在执行中。")
            return
        if not self.rows:
            messagebox.showinfo("提示", "请先读取清单，或确认数据源已配置。")
            return
        if not self.apply_var.get():
            if not messagebox.askyesno("空跑模式", "当前未勾选「连接 POC 录入」，一键执行将只做读表/映射/校验，不写 POC。继续？"):
                return
        title = self.auto_dir.get()
        _, kinds = RECORD_TYPES.get(title, ("outbound", ("领用", "转出")))
        use_rows = [x for x in self.rows if x.get("kind") in kinds
                    and x.get("record_state") in ("新增", "待录入")
                    and x.get("brand_state") not in ("品牌待确认", "不入库-待确认", "不入库")]
        if not use_rows:
            messagebox.showinfo("提示", "所选类型没有待录入的明细。")
            return
        if not messagebox.askyesno("一键执行确认",
                                   f"即将一键执行：{title} {len(use_rows)} 条明细。\n"
                                   f"速度={self.speed_var.get()}，"
                                   f"模式={'预演（只填不保存）' if bool(getattr(self,'preview_var',None) and self.preview_var.get()) else '正式'}，"
                                   f"保存={bool(self.save_var.get()) and not bool(getattr(self,'preview_var',None) and self.preview_var.get())}，"
                                   f"审核={bool(self.approve_var.get() and self.save_var.get()) and not bool(getattr(self,'preview_var',None) and self.preview_var.get())}。\n"
                                   f"中途可点「紧急停止」，进度自动保存为断点。\n是否开始？"):
            return
        self.enh_busy = True
        self.auto_run_btn.configure(state="disabled")
        self.auto_stop_btn.configure(state="normal")
        self.pbar.configure(value=0)
        self.runner.set_callbacks(
            read=lambda: use_rows,
            map=lambda rows: {"warnings": enh.HeaderMapper.validate(self.cfg.get("column_map", {}))},
            entry=self._entry_callback,
            verify=self._verify_callback,
            report=self._report_callback,
        )
        self.sess = enh.OperationLog().start_session()
        self.runner.set_session(self.sess)

        def work():
            result = self.runner.run(direction=title)
            def done():
                self.enh_busy = False
                self.auto_run_btn.configure(state="normal")
                self.auto_stop_btn.configure(state="disabled")
                self.pbar.configure(value=100)
                self.enh_status.set(result.get("summary", "完成"))
                self._refresh_ckpt()
                self._log("[一键] " + result.get("summary", ""))
                if result.get("report"):
                    messagebox.showinfo("一键流程完成",
                                        result.get("summary", "") + f"\n\n校验报告：\n{result['report']}")
                else:
                    messagebox.showinfo("一键流程完成", result.get("summary", "完成"))
            self.root.after(0, done)
        threading.Thread(target=self._com_thread(work, "一键自动化"), daemon=True).start()

    def stop_click(self):
        if self.enh_busy:
            self.runner.cancel()
            self.enh_status.set("正在停止…（已录入条目会保留为断点）")
            self._log("[一键] 已发出紧急停止请求")

# ===== 页签二：结存对账 =====
    def _update_balance_metrics(self):
        """结存对账指标卡：与 reconcile/差异表使用同一份 diff_rows 真实结果。"""
        try:
            rows = getattr(self, "diff_rows", []) or []
            n = len(rows)
            eq = sum(1 for d in rows if d.get("direction") == "一致")
            diff = n - eq
            dw = 0.0
            for d in rows:
                if d.get("direction") == "一致":
                    continue
                try:
                    dw += abs(float(d.get("diff_weight") or 0))
                except (TypeError, ValueError):
                    pass
            self.bal_metric_total_var.set(str(n) if n else "—")
            self.bal_metric_ok_var.set(str(eq) if n else "—")
            self.bal_metric_diff_var.set(str(diff) if n else "—")
            self.bal_metric_dw_var.set(f"{dw:,.2f}" if n else "—")
        except Exception:
            pass

    def _build_balance_tab(self, parent):
        _, right = uik.make_page_header(
            parent, "结存对账", "库存报表结存 vs POC 库存 · 差异定位与逐批核对")
        uik.make_button(right, "读取表格结存", "primary", self.read_balance).pack(
            side="right", padx=(8, 0), pady=4)
        uik.make_button(right, "刷新", "secondary.Outline", self.refresh_all).pack(
            side="right", padx=(8, 0), pady=4)

        # 数据源 / 比对操作卡
        c0 = uik.Card(parent, padx=16, pady=11)
        c0.pack(fill="x", pady=(0, 12))
        row0 = tk.Frame(c0.inner, bg=uik.CARD)
        row0.pack(fill="x")
        tk.Label(row0, text="POC 导出表（导出后直接读取）:", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 6))
        ep = uik.make_entry(row0, textvariable=self.poc_export_var, width=46)
        ep.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 6))
        uik.make_button(row0, "浏览…", "secondary.Outline",
                        self._browse_poc_export).pack(side="left", padx=(0, 12))
        self.bal_stat = tk.StringVar(value="尚未读取表格结存")
        tk.Label(row0, textvariable=self.bal_stat, bg=uik.CARD, fg=uik.TEXT,
                 font=uik.F(9, "bold")).pack(side="left")
        row1 = tk.Frame(c0.inner, bg=uik.CARD)
        row1.pack(fill="x", pady=(10, 0))
        # 结存对账改为直接读 POC 导出表，不再显示『从 POC 取库存』界面读取按钮
        self.fetch_btn = uik.make_button(row1, "从 POC 取库存", "secondary.Outline",
                                         self.fetch_poc_stock)
        uik.make_button(row1, "导入/重读 POC 导出表", "secondary.Outline",
                        self.import_poc_export).pack(side="left", padx=(0, 6))
        uik.make_button(row1, "重新比对", "secondary.Outline", self.reconcile).pack(
            side="left", padx=(0, 6))
        uik.make_button(row1, "生成补平清单", "secondary.Outline",
                        self.build_adjust).pack(side="left", padx=(0, 6))
        uik.make_button(row1, "导出差异 CSV", "secondary.Outline", self.export_diff).pack(
            side="left", padx=(0, 6))
        # only_diff 已初始化
        tk.Checkbutton(row1, text="只看差异", variable=self.only_diff,
                       command=self._render_diff, bg=uik.CARD, fg=uik.TEXT,
                       activebackground=uik.CARD, selectcolor="#FFFFFF",
                       font=uik.F(9), bd=0, highlightthickness=0,
                       cursor="hand2").pack(side="left", padx=(12, 0))

        self.bal_metric_total_var = tk.StringVar(value="—")
        self.bal_metric_ok_var = tk.StringVar(value="—")
        self.bal_metric_diff_var = tk.StringVar(value="—")
        self.bal_metric_dw_var = tk.StringVar(value="—")
        uik.metric_row(parent, [
            {"title": "结存批次", "var": self.bal_metric_total_var, "unit": "批",
             "sub_var": tk.StringVar(value="报表结存有效行"), "accent": uik.PRIMARY},
            {"title": "账实一致", "var": self.bal_metric_ok_var, "unit": "批",
             "sub_var": tk.StringVar(value="件数与重量均一致"), "accent": uik.SUCCESS},
            {"title": "存在差异", "var": self.bal_metric_diff_var, "unit": "批",
             "sub_var": tk.StringVar(value="需进一步核对处理"), "accent": uik.DANGER},
            {"title": "差异重量", "var": self.bal_metric_dw_var, "unit": "kg",
             "sub_var": tk.StringVar(value="差异行重量差绝对值合计"), "accent": uik.WARNING},
        ])

        # 连接 POC 补平（默认空跑，不碰 POC）
        c1 = uik.Card(parent, padx=16, pady=11)
        c1.pack(fill="x", pady=(0, 12))
        uik.card_title(c1, "连接 POC 补平", "默认三项全勾：连接补平 / 保存草稿 / 审核；调减出库可选其他出库（默认）或领用出库；执行前仍需确认，审核不可撤回")
        self.adj_apply_var = tk.BooleanVar(value=True)
        self.adj_save_var = tk.BooleanVar(value=True)
        self.adj_approve_var = tk.BooleanVar(value=True)
        self.adj_use_outbound_var = tk.BooleanVar(
            value=bool(self.cfg.get("adjust_use_issue_outbound", False)))
        ar = tk.Frame(c1.inner, bg=uik.CARD)
        ar.pack(fill="x")
        tk.Checkbutton(ar, text="调减走领用出库（默认其他出库）",
                       variable=self.adj_use_outbound_var,
                       command=self._on_adjust_outbound_mode_toggle,
                       bg=uik.CARD, fg=uik.TEXT, activebackground=uik.CARD,
                       selectcolor="#FFFFFF", font=uik.F(10), bd=0,
                       highlightthickness=0, cursor="hand2").pack(side="left", padx=(0, 14))
        for txt, var, cmd, fg in [
            ("连接 POC 补平", self.adj_apply_var, None, uik.TEXT),
            ("保存草稿(待审核)", self.adj_save_var, None, uik.TEXT),
            ("审核(高风险)", self.adj_approve_var, self._on_approve_toggle, uik.WARNING),
        ]:
            tk.Checkbutton(ar, text=txt, variable=var, command=cmd, bg=uik.CARD, fg=fg,
                           activebackground=uik.CARD, activeforeground=fg,
                           selectcolor="#FFFFFF", font=uik.F(10), bd=0,
                           highlightthickness=0, cursor="hand2").pack(side="left", padx=(0, 14))
        self.adj_btn = uik.make_button(ar, "执行补平", "primary", self.start_adjust,
                                       state="disabled")
        self.adj_btn.pack(side="left", padx=(12, 6))
        self.retry_btn = uik.make_button(ar, "重跑失败条目", "secondary.Outline",
                                         self.retry_failed_adjust, state="disabled")
        self.retry_btn.pack(side="left", padx=(0, 8))
        self.adj_stat = tk.StringVar(value="⛔ 禁止补平：请先选择并导入 POC 导出表")
        tk.Label(c1.inner, textvariable=self.adj_stat, bg=uik.CARD, fg=uik.DANGER,
                 font=uik.F(9)).pack(anchor="w", pady=(8, 0))

        # 结存核对明细
        c2 = uik.Card(parent, padx=16, pady=12)
        c2.pack(fill="x")
        uik.card_title(c2, "结存核对明细", "按批号 + 等级 + 仓库匹配 · 右键表头可筛选")
        bf = tk.Frame(c2.inner, bg=uik.CARD)
        bf.pack(fill="both", expand=True)
        cols = ("brand", "spec", "batch", "grade", "t_pcs", "t_wt", "p_pcs", "p_wt",
                "d_pcs", "d_wt", "direction", "note")
        self.bal_tree = ttk.Treeview(bf, columns=cols, show="headings", height=14)
        heads = {"batch": "批号", "brand": "品牌", "spec": "规格", "grade": "等级",
                 "t_pcs": "表结存件", "t_wt": "表结存重", "p_pcs": "POC件", "p_wt": "POC重",
                 "d_pcs": "件差", "d_wt": "重差", "direction": "调平建议", "note": "备注"}
        widths = {"batch": 160, "brand": 90, "spec": 90, "grade": 60, "t_pcs": 80,
                  "t_wt": 90, "p_pcs": 70, "p_wt": 80, "d_pcs": 70, "d_wt": 80,
                  "direction": 120, "note": 150}
        num_cols = {"t_pcs", "t_wt", "p_pcs", "p_wt", "d_pcs", "d_wt"}
        for c in cols:
            self.bal_tree.heading(c, text=heads[c] + " ▼",
                                  command=lambda _c=c: self._sort_by(_c))
            anchor = "e" if c in num_cols else ("center" if c == "grade" else "w")
            self.bal_tree.column(c, width=widths[c], anchor=anchor)
        self.bal_tree.tag_configure("ok", foreground=uik.SUCCESS)
        self.bal_tree.tag_configure("bad", foreground=uik.DANGER)
        self.bal_tree.tag_configure("warn", foreground=uik.WARNING)
        self.bal_tree.tag_configure("zebra_even", background=uik.CARD)
        self.bal_tree.tag_configure("zebra_odd", background=uik.ROW_ALT)
        ysb = ttk.Scrollbar(bf, orient="vertical", command=self.bal_tree.yview)
        self.bal_tree.configure(yscroll=ysb.set)
        self.bal_tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self._enable_copy(self.bal_tree, "bal")
# ===== 页签三：定重校验（独立选日期页签） =====
    def _update_fix_metrics(self):
        """定重校验指标卡：全部从 fix_rows 真实结果汇总。"""
        try:
            rows = getattr(self, "fix_rows", []) or []
            n = len(rows)
            normal = sum(1 for r in rows if r.get("status") in ("正常", "正常(无POC基准)"))
            pending = sum(1 for r in rows if ("待核" in str(r.get("status") or "")
                                              or "待确认" in str(r.get("status") or "")))
            suspect = n - normal
            self.fix_metric_total_var.set(str(n) if n else "—")
            self.fix_metric_ok_var.set(str(normal) if n else "—")
            self.fix_metric_bad_var.set(str(suspect) if n else "—")
            self.fix_metric_pend_var.set(str(pending) if n else "—")
            try:
                src = ("POC 导出表" if self.poc_stock_source == "export"
                       else "POC 界面回读" if self.poc_stock_source == "poc_ui" else "未导入")
                self.fix_basis_var.set(f"定重基准：{src}（{len(self.poc_stock or {})} 批号）")
            except Exception:
                pass
        except Exception:
            pass

    def _build_fix_tab(self, parent):
        _, right = uik.make_page_header(
            parent, "定重校验", "按 POC 库存定重基准核对报表重量 · 定位偏重 / 偏轻批次")
        uik.make_button(right, "读取并校验", "primary", self.run_fix_check).pack(
            side="right", padx=(8, 0), pady=4)
        uik.make_button(right, "刷新页签", "secondary.Outline",
                        self._fill_fix_sheets).pack(side="right", padx=(8, 0), pady=4)

        c0 = uik.Card(parent, padx=16, pady=11)
        c0.pack(fill="x", pady=(0, 12))
        row0 = tk.Frame(c0.inner, bg=uik.CARD)
        row0.pack(fill="x")
        tk.Label(row0, text="报表日期页签:", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 6))
        self.fix_sheet_var = tk.StringVar()
        self.fix_sheet_combo = ttk.Combobox(row0, textvariable=self.fix_sheet_var, width=16,
                                            state="readonly", font=uik.F(10))
        self.fix_sheet_combo.pack(side="left", padx=(0, 12))
        self.fix_only_var = tk.BooleanVar(value=True)
        tk.Checkbutton(row0, text="仅看可疑", variable=self.fix_only_var,
                       command=self._render_fix, bg=uik.CARD, fg=uik.TEXT,
                       activebackground=uik.CARD, selectcolor="#FFFFFF",
                       font=uik.F(9), bd=0, highlightthickness=0,
                       cursor="hand2").pack(side="left", padx=(0, 12))
        self.fix_sign_btn = uik.make_button(row0, "差方向: 结-应", "secondary.Outline",
                                            self._toggle_fix_sign)
        self.fix_sign_btn.pack(side="left", padx=(0, 6))
        uik.make_button(row0, "导出 CSV", "secondary.Outline", self.export_fixed).pack(
            side="left", padx=(0, 6))
        uik.make_button(row0, "导出待改单包重", "secondary.Outline",
                        self.export_fix_pack).pack(side="left", padx=(0, 6))
        self.fix_stat = tk.StringVar(value="尚未读取")
        tk.Label(c0.inner, textvariable=self.fix_stat, bg=uik.CARD, fg=uik.TEXT,
                 font=uik.F(9, "bold")).pack(anchor="w", pady=(8, 0))

        self.fix_metric_total_var = tk.StringVar(value="—")
        self.fix_metric_ok_var = tk.StringVar(value="—")
        self.fix_metric_bad_var = tk.StringVar(value="—")
        self.fix_metric_pend_var = tk.StringVar(value="—")
        uik.metric_row(parent, [
            {"title": "校验批号", "var": self.fix_metric_total_var, "unit": "批",
             "sub_var": tk.StringVar(value="定重档有效批次"), "accent": uik.PRIMARY},
            {"title": "定重正常", "var": self.fix_metric_ok_var, "unit": "批",
             "sub_var": tk.StringVar(value="重量偏差在容差内"), "accent": uik.SUCCESS},
            {"title": "可疑批次", "var": self.fix_metric_bad_var, "unit": "批",
             "sub_var": tk.StringVar(value="偏重橙 / 偏轻红"), "accent": uik.DANGER},
            {"title": "待确认", "var": self.fix_metric_pend_var, "unit": "批",
             "sub_var": tk.StringVar(value="无 POC 基准待人工核对"), "accent": uik.PRIMARY},
        ])

        c1 = uik.Card(parent, padx=16, pady=12)
        c1.pack(fill="x", pady=(0, 12))
        uik.card_title(c1, "定重校验明细", "报表重量 vs 定重基准重量 · 偏重橙 / 偏轻红 / 待确认蓝")
        bf = tk.Frame(c1.inner, bg=uik.CARD)
        bf.pack(fill="both", expand=True)
        cols = ("batch", "brand", "spec", "grade", "pieces", "weight",
                "expected", "diff", "table_unit", "pack", "poc_unit", "status", "reason")
        tree = ttk.Treeview(bf, columns=cols, show="headings", height=16)
        heads = {"batch": "批号", "brand": "品牌", "spec": "规格", "grade": "等级",
                 "pieces": "结存件", "weight": "结存重", "expected": "应有重",
                 "diff": "重量差", "table_unit": "重÷件",
                 "pack": "单包重", "poc_unit": "档案单重", "status": "状态",
                 "reason": "说明"}
        widths = {"batch": 145, "brand": 80, "spec": 80, "grade": 45, "pieces": 58,
                  "weight": 76, "expected": 76, "diff": 78, "table_unit": 62,
                  "pack": 72, "poc_unit": 76, "status": 108, "reason": 200}
        num_cols = {"pieces", "weight", "expected", "diff", "table_unit", "pack", "poc_unit"}
        for c in cols:
            tree.heading(c, text=heads[c] + " ▼")
            anchor = "e" if c in num_cols else ("center" if c in ("grade", "status") else "w")
            tree.column(c, width=widths[c], anchor=anchor)
        tree.tag_configure("ok", foreground=uik.SUCCESS)
        tree.tag_configure("pending", foreground=uik.PRIMARY)
        tree.tag_configure("heavy", foreground=uik.WARNING)
        tree.tag_configure("light", foreground=uik.DANGER)
        tree.tag_configure("bad", foreground=uik.DANGER)
        tree.tag_configure("zebra_even", background=uik.CARD)
        tree.tag_configure("zebra_odd", background=uik.ROW_ALT)
        ysb = ttk.Scrollbar(bf, orient="vertical", command=tree.yview)
        xsb = ttk.Scrollbar(bf, orient="horizontal", command=tree.xview)
        tree.configure(yscroll=ysb.set, xscroll=xsb.set)
        xsb.pack(side="bottom", fill="x")
        tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self.fix_tree = tree
        self.fix_rows = []
        self._enable_copy(tree, "fix")

        c2 = uik.Card(parent, padx=16, pady=11)
        c2.pack(fill="x")
        uik.card_title(c2, "校验参数", "定重基准与偏差方向")
        pr = tk.Frame(c2.inner, bg=uik.CARD)
        pr.pack(fill="x")
        self.fix_basis_var = tk.StringVar(value="定重基准：未导入")
        tk.Label(pr, textvariable=self.fix_basis_var, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 18))
        tk.Label(pr, text="容差口径：与 POC 定重单件重比对（校验/回读逻辑保持不变）",
                 bg=uik.CARD, fg=uik.MUTED, font=uik.F(9)).pack(side="left", padx=(0, 18))
        tk.Label(pr, text="颜色：橙=偏重 · 红=偏轻/错误值 · 蓝=待确认", bg=uik.CARD,
                 fg=uik.SUBTLE, font=uik.F(8)).pack(side="right")
# ===== 页签四：申请单 × 库存报表 核对 =====
    REQ_STATUS_TEXT = {"matched": "库存有", "batch_mismatch": "批号待核",
                        "grade_mismatch": "等级待核", "missing": "库存无",
                        "unused": "库存闲置", "unused_alias": "疑似闲置"}

    def _update_req_metrics(self):
        """申请单核对指标卡：只统计 req_data 真实数据。"""
        try:
            rows = getattr(self, "req_data", []) or []
            n = len(rows)
            c = {k: 0 for k in self.REQ_STATUS_TEXT}
            for x in rows:
                st = x.get("status")
                if st in c:
                    c[st] += 1
            self.req_metric_total_var.set(str(n) if n else "—")
            self.req_metric_ok_var.set(str(c["matched"]) if n else "—")
            self.req_metric_pend_var.set(str(c["batch_mismatch"] + c["grade_mismatch"]) if n else "—")
            self.req_metric_miss_var.set(str(c["missing"]) if n else "—")
            self.req_metric_idle_var.set(str(c["unused"] + c["unused_alias"]) if n else "—")
        except Exception:
            pass

    def _build_req_tab(self, parent):
        _, right = uik.make_page_header(
            parent, "申请单核对", "申请单 × 库存报表 · 按批号 / 件数 / 重量逐项匹配")
        uik.make_button(right, "开始核对", "primary", self._run_req_compare).pack(
            side="right", padx=(8, 0), pady=4)
        uik.make_button(right, "导出核对 CSV", "secondary.Outline",
                        self._export_req_csv).pack(side="right", padx=(8, 0), pady=4)

        c0 = uik.Card(parent, padx=16, pady=11)
        c0.pack(fill="x", pady=(0, 12))
        row0 = tk.Frame(c0.inner, bg=uik.CARD)
        row0.pack(fill="x")
        tk.Label(row0, text="领料申请单:", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(0, 6))
        req_entry = uik.make_entry(row0, textvariable=self.req_var, width=44)
        req_entry.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 6))
        req_entry.bind("<FocusOut>", self._on_req_entry_change)
        req_entry.bind("<Return>", self._on_req_entry_change)
        uik.make_button(row0, "选文件…", "secondary.Outline", self._browse_req).pack(
            side="left", padx=(0, 6))
        uik.make_button(row0, "最新申请单", "secondary.Outline", self._pick_latest_req).pack(
            side="left", padx=(0, 6))
        tk.Label(row0, text="页签:", bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(8, 4))
        self.req_sheet_combo = ttk.Combobox(row0, textvariable=self.req_sheet_var, width=16,
                                            state="readonly", font=uik.F(10))
        self.req_sheet_combo.pack(side="left", padx=(0, 8))
        self.req_sheet_combo.bind("<<ComboboxSelected>>", self._on_req_sheet_pick)

        row1 = tk.Frame(c0.inner, bg=uik.CARD)
        row1.pack(fill="x", pady=(10, 0))
        self.req_only_var = tk.BooleanVar(value=False)
        self.req_only_unused_var = tk.BooleanVar(value=False)

        def _pick_problem():
            if self.req_only_var.get():
                self.req_only_unused_var.set(False)
            self._render_req()

        def _pick_unused():
            if self.req_only_unused_var.get():
                self.req_only_var.set(False)
            self._render_req()

        tk.Checkbutton(row1, text="只看库存无 / 待核", variable=self.req_only_var,
                       command=_pick_problem, bg=uik.CARD, fg=uik.TEXT,
                       activebackground=uik.CARD, selectcolor="#FFFFFF", font=uik.F(9),
                       bd=0, highlightthickness=0, cursor="hand2").pack(side="left", padx=(0, 14))
        tk.Checkbutton(row1, text="只看库存闲置（申请单未领用）",
                       variable=self.req_only_unused_var, command=_pick_unused, bg=uik.CARD,
                       fg=uik.TEXT, activebackground=uik.CARD, selectcolor="#FFFFFF",
                       font=uik.F(9), bd=0, highlightthickness=0,
                       cursor="hand2").pack(side="left", padx=(0, 14))
        self.req_stat_var = tk.StringVar(value="尚未核对")
        tk.Label(row1, textvariable=self.req_stat_var, bg=uik.CARD, fg=uik.MUTED,
                 font=uik.F(9)).pack(side="left", padx=(10, 0))

        self.req_metric_total_var = tk.StringVar(value="—")
        self.req_metric_ok_var = tk.StringVar(value="—")
        self.req_metric_pend_var = tk.StringVar(value="—")
        self.req_metric_miss_var = tk.StringVar(value="—")
        self.req_metric_idle_var = tk.StringVar(value="—")
        uik.metric_row(parent, [
            {"title": "申请单", "var": self.req_metric_total_var, "unit": "条",
             "sub_var": tk.StringVar(value="申请单有效明细行"), "accent": uik.PRIMARY},
            {"title": "库存有", "var": self.req_metric_ok_var, "unit": "条",
             "sub_var": tk.StringVar(value="批号 / 件数 / 重量匹配"), "accent": uik.SUCCESS},
            {"title": "待核", "var": self.req_metric_pend_var, "unit": "条",
             "sub_var": tk.StringVar(value="批号或等级待人工核对"), "accent": uik.WARNING},
            {"title": "库存无", "var": self.req_metric_miss_var, "unit": "条",
             "sub_var": tk.StringVar(value="库存报表未找到对应批号"), "accent": uik.DANGER},
            {"title": "库存闲置", "var": self.req_metric_idle_var, "unit": "条",
             "sub_var": tk.StringVar(value="含疑似厂家名差异"), "accent": uik.PRIMARY},
        ])

        c1 = uik.Card(parent, padx=16, pady=12)
        c1.pack(fill="x")
        uik.card_title(c1, "申请单匹配明细", "按领料申请单与库存报表逐项核对 · 单击列头排序 / 右键列头筛选")
        bf = tk.Frame(c1.inner, bg=uik.CARD)
        bf.pack(fill="both", expand=True)
        cols = ("side", "brand", "spec", "batch", "grade", "pieces", "status", "note")
        tree = ttk.Treeview(bf, columns=cols, show="headings", height=16)
        heads = {"side": "栏", "brand": "厂家", "spec": "规格", "batch": "批号",
                 "grade": "等级", "pieces": "件数", "status": "状态", "note": "说明"}
        widths = {"side": 45, "brand": 100, "spec": 90, "batch": 160, "grade": 55,
                  "pieces": 60, "status": 80, "note": 220}
        for c in cols:
            tree.heading(c, text=heads[c] + " ▼")
            anchor = "e" if c == "pieces" else ("center" if c in ("side", "grade", "status") else "w")
            tree.column(c, width=widths[c], anchor=anchor)
        tree.tag_configure("ok", foreground=uik.SUCCESS)
        tree.tag_configure("warn", foreground=uik.WARNING)
        tree.tag_configure("bad", foreground=uik.DANGER)
        tree.tag_configure("idle", foreground=uik.PRIMARY)
        tree.tag_configure("idle2", foreground=uik.WARNING)
        tree.tag_configure("zebra_even", background=uik.CARD)
        tree.tag_configure("zebra_odd", background=uik.ROW_ALT)
        ysb = ttk.Scrollbar(bf, orient="vertical", command=tree.yview)
        xsb = ttk.Scrollbar(bf, orient="horizontal", command=tree.xview)
        tree.configure(yscroll=ysb.set, xscroll=xsb.set)
        xsb.pack(side="bottom", fill="x")
        tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self.req_tree = tree
        self._enable_copy(tree, "req")
        # 左键单击列头：排序；右键列头：筛选面板；双击数据行复制
        tree.bind("<Button-1>", self._req_head_click)
        tree.bind("<Button-3>", lambda e: self._popup_right(tree, e, "req"))
        tree.bind("<Double-1>", self._req_double)
    def _req_head_click(self, event):
        """左键单击列头：升/降序切换。"""
        col = self.req_tree.identify_column(event.x)
        row = self.req_tree.identify_row(event.y)
        if row or not col:
            return
        cols = self.req_tree["columns"]
        idx = int(col.lstrip("#")) - 1
        if 0 <= idx < len(cols):
            self._sort_req_by(cols[idx])

    def _req_double(self, event):
        """双击数据行复制单元格；双击列头忽略（排序已由单击完成）。"""
        row = self.req_tree.identify_row(event.y)
        if row:
            self._copy_cell(self.req_tree, event)

    def _valid_req_path(self, p):
        """申请单路径是否可用：文件存在、不是 WPS 的 ~$ 锁文件、扩展名是 Excel。"""
        if not p or not os.path.isfile(p):
            return False
        if os.path.basename(p).startswith("~$"):
            return False
        return p.lower().endswith((".xlsx", ".xlsm", ".xls"))

    def _default_req_path(self):
        """取配置里保存的申请单；否则在常见桌面目录找最新的「*领料申请单*.xlsx」。"""
        saved = (self.cfg.get("req_path") or "").strip()
        if self._valid_req_path(saved):
            return saved
        dirs = [r"E:\桌面", os.path.expanduser("~/Desktop"), os.path.expanduser("~/桌面")]
        best, bt = None, 0
        for d in dirs:
            if not os.path.isdir(d):
                continue
            for f in glob.glob(os.path.join(d, "*领料申请单*.xlsx")):
                # 排除 WPS 打开时生成的 ~$ 临时锁文件（不是真实表格，读它会 Permission denied）
                if os.path.basename(f).startswith("~$"):
                    continue
                mt = os.path.getmtime(f)
                if mt > bt:
                    bt, best = mt, f
        return best

    def _browse_req(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if p:
            self.req_var.set(p)
            self._fill_req_sheets(p)
            self.cfg["req_path"] = p
            self._sync_cfg(save_path=False)

    def _pick_latest_req(self):
        p = self._default_req_path()
        if p:
            self.req_var.set(p)
            self.cfg["req_path"] = p
            self._fill_req_sheets(p)
            self._sync_cfg(save_path=False)
        else:
            messagebox.showinfo("提示", "未在桌面找到领料申请单 .xlsx，请手动选文件")

    def _on_req_entry_change(self, *_a):
        """手输/粘贴申请单路径后校验：是 ~$ 锁文件或不存在就自动换回真实文件。"""
        p = self.req_var.get().strip()
        if self._valid_req_path(p):
            self.cfg["req_path"] = p
            self._fill_req_sheets(p)
        else:
            fixed = self._default_req_path()
            if fixed:
                self.req_var.set(fixed)
                self.cfg["req_path"] = fixed
                self._fill_req_sheets(fixed)

    def _on_req_sheet_pick(self, *_a):
        self.req_stat_var.set(f"已选页签：{self.req_sheet_var.get()}，点「开始核对」")

    def _fill_req_sheets(self, path):
        # 路径是 WPS 锁文件 / 已不存在 / 非 Excel：自动回退到桌面真实的最新申请单
        if not self._valid_req_path(path):
            fixed = self._default_req_path()
            if fixed and fixed != path:
                path = fixed
                self.req_var.set(path)
                self.cfg["req_path"] = path
            else:
                self.req_sheet_combo["values"] = []
                self.req_sheet_var.set("")
                self.req_stat_var.set("申请单路径无效，请点「最新申请单」或「选文件…」")
                self._log(f"申请单路径无效: {path}")
                return
        try:
            names = core.list_request_sheets(path)
        except Exception as e:
            self.req_sheet_combo["values"] = []
            self.req_sheet_var.set("")
            self.req_stat_var.set("读取页签失败，请重新选文件")
            self._log(f"读取申请单页签失败: {e}")
            return
        self.req_sheet_combo["values"] = names
        if names:
            # 页签顺序不保证最新在首，默认选日期最大的那个（最新申请单日期）
            latest = core.latest_request_sheet(names)
            self.req_sheet_var.set(latest or names[0])
            self.req_stat_var.set(f"已载入 {len(names)} 个页签，默认最新 {latest}，点「开始核对」")
        else:
            self.req_sheet_var.set("")
            self.req_stat_var.set("该文件没有页签")

    def _run_req_compare(self):
        p = self.req_var.get().strip()
        if not self._valid_req_path(p):
            p = self._default_req_path()
            if p:
                self.req_var.set(p)
                self.cfg["req_path"] = p
        if not self._valid_req_path(p):
            messagebox.showinfo("提示", "请先选择领料申请单文件（桌面上的 ~$ 临时文件不是表格，不能选）")
            return
        # 页签下拉为空（刚换文件 / 启动没载入）时，先补填页签
        if not self.req_sheet_combo["values"]:
            self._fill_req_sheets(p)
        sheet = self.req_sheet_var.get().strip()
        if not sheet:
            messagebox.showinfo("提示", "请先在「页签」下拉里选择申请单日期页签")
            return
        try:
            rows = core.read_request_rows(p, sheet)
            res = core.compare_request_stock(rows, self.cfg)
            self.req_data = res["rows"]
            s = res["summary"]
            self.req_stat_var.set(
                f"[{sheet}] 申请单 {s['total']} 条｜库存有 {s['matched']}｜"
                f"待核 {s['batch_mismatch'] + s['grade_mismatch']}｜库存无 {s['missing']}｜"
                f"库存闲置 {s.get('unused', 0)}（疑似厂家名差异 {s.get('unused_alias', 0)}）")
            self._render_req()
            self._log(f"申请单核对完成（{os.path.basename(p)} / {sheet}）："
                      f"申请单 {s['total']} 条 → 库存有 {s['matched']}、"
                      f"待核 {s['batch_mismatch'] + s['grade_mismatch']}、库存无 {s['missing']}；"
                      f"另有库存闲置 {s.get('unused', 0)} 条、"
                      f"疑似厂家名填写差异 {s.get('unused_alias', 0)} 条（需人工核对）")
        except Exception as e:
            self._log(f"申请单核对失败: {e}")
            messagebox.showerror("错误", f"申请单核对失败:\n{e}")

    _REQ_FIELD = {
        "side": "side", "brand": "brand", "spec": "spec", "batch": "batch",
        "grade": "grade", "pieces": "pieces", "status": "status", "note": "note",
    }
    _REQ_NUM = {"pieces"}

    def _sort_req_by(self, col):
        if self.req_sort_col == col:
            self.req_sort_reverse = not self.req_sort_reverse
        else:
            self.req_sort_col = col
            self.req_sort_reverse = False
        self._render_req()

    def _req_sort_key(self, col, d):
        val = d.get(self._REQ_FIELD[col])
        if col in self._REQ_NUM:
            try:
                return float(val) if val is not None else 0.0
            except (TypeError, ValueError):
                return 0.0
        return str(val or "")

    def _render_req(self):
        for i in self.req_tree.get_children():
            self.req_tree.delete(i)
        only_problem = self.req_only_var.get()
        only_unused = getattr(self, "req_only_unused_var", None)
        only_unused = only_unused.get() if only_unused is not None else False
        rows = []
        problem = ("missing", "batch_mismatch", "grade_mismatch")
        for x in self.req_data:
            if only_unused:
                if x["status"] not in ("unused", "unused_alias"):
                    continue
            elif only_problem and x["status"] not in problem:
                continue
            if not self._pass_filters("req", x):
                continue
            rows.append(x)
        if self.req_sort_col:
            rows.sort(key=lambda d: self._req_sort_key(self.req_sort_col, d),
                      reverse=self.req_sort_reverse)
        for idx, x in enumerate(rows):
            tag = {"matched": "ok", "batch_mismatch": "warn",
                   "grade_mismatch": "warn", "missing": "bad",
                   "unused": "idle", "unused_alias": "idle2"}[x["status"]]
            ztag = "zebra_odd" if idx % 2 else "zebra_even"
            pieces = "" if x.get("pieces") is None else x["pieces"]
            self.req_tree.insert(
                "", "end",
                values=(x["side"], x["brand"], x["spec"], x["batch"], x["grade"],
                        pieces, self.REQ_STATUS_TEXT[x["status"]], x["note"]),
                tags=(tag, ztag))
        # 列头箭头：当前排序列标 ▲/▼，其余恢复普通文字
        heads = {"side": "栏", "brand": "厂家", "spec": "规格", "batch": "批号",
                 "grade": "等级", "pieces": "件数", "status": "状态", "note": "说明"}
        for c, txt in heads.items():
            arrow = ""
            if self.req_sort_col == c:
                arrow = " ▲" if not self.req_sort_reverse else " ▼"
            self.req_tree.heading(c, text=txt + arrow)
        self._update_req_metrics()

    def _export_req_csv(self):
        if not self.req_data:
            messagebox.showinfo("提示", "还没有核对结果，请先点「开始核对」")
            return
        path = filedialog.asksaveasfilename(defaultextension=".csv",
                                            filetypes=[("CSV", "*.csv")])
        if not path:
            return
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["栏", "厂家", "规格", "批号", "等级", "件数", "状态", "说明"])
            for x in self.req_data:
                w.writerow([x["side"], x["brand"], x["spec"], x["batch"], x["grade"],
                            "" if x.get("pieces") is None else x["pieces"],
                            self.REQ_STATUS_TEXT[x["status"]], x["note"]])
        self._log(f"申请单核对结果已导出: {path}")

    def _fill_fix_sheets(self):
        """把报表里的日期页签填到独立校验页下拉，默认选第一个（最新日期）。"""
        p = self.path_var.get().strip()
        if not p or not os.path.exists(p):
            return
        try:
            names = core.list_sheets_for(dict(self.cfg, excel_path=p))
            self.fix_sheet_combo["values"] = names
            if names and not self.fix_sheet_var.get():
                self.fix_sheet_var.set(names[0])
        except Exception as e:
            self._log(f"读取页签失败: {e}")

    def run_fix_check(self):
        """按所选日期页签读取结存，跑定重单件重/单包重校验。"""
        p = self.path_var.get().strip()
        if not p or not os.path.exists(p):
            messagebox.showinfo("提示", "请先在顶部选择库存报表")
            return
        sheet = self.fix_sheet_var.get().strip()
        cfg2 = dict(self.cfg)
        cfg2["excel_path"] = p
        try:
            balance = core.read_balance(cfg2, sheet or None)
        except Exception as e:
            self._log(f"读取结存失败: {e}")
            messagebox.showerror("错误", f"读取结存失败:\n{e}")
            return
        if not self.poc_stock:
            self._log("未导入 POC 导出表：档案单件重一列留空，校验仍以表内单包重为准。")
        self.fix_rows = core.check_fixed_weight(balance, self.poc_stock, cfg2)
        bad = [r for r in self.fix_rows if r["status"] not in ("正常", "正常(无POC基准)")]
        self.fix_stat.set(f"页签 {sheet or cfg2.get('sheet_name', '')}：定重档 {len(self.fix_rows)} 条；可疑 {len(bad)} 条")
        self._log(f"定重校验（{sheet or cfg2.get('sheet_name', '')}）：{len(self.fix_rows)} 条，可疑 {len(bad)} 条。")
        self._render_fix()

    def _render_fix(self):
        tree = self.fix_tree
        for i in tree.get_children():
            tree.delete(i)
        only = self.fix_only_var.get()
        sign = self.fix_diff_sign.get()
        for idx, r in enumerate(self.fix_rows):
            status = r["status"]
            if only and status in ("正常", "正常(无POC基准)"):
                continue
            if not self._pass_filters("fix", r):
                continue
            # 颜色规范：正常=绿；待核/待确认=蓝（蓝色只用于待确认）；偏重=橙；偏轻/错误值/缺失=红
            if status in ("正常", "正常(无POC基准)"):
                tag = "ok"
            elif "待核" in status or "待确认" in status:
                tag = "pending"
            elif status in ("单包重量错误值", "单包重量缺失"):
                tag = "bad"
            else:
                wd = r.get("weight_diff")
                if wd is None:
                    tag = "bad"
                elif wd > 0:
                    tag = "heavy"
                else:
                    tag = "light"
            poc_unit = "" if r["poc_unit"] is None else f"{r['poc_unit']:.2f}"
            pack = r["pack_weight"] if r["pack_weight"] is not None else (r["pack_raw"] or "")
            table_unit = "" if r["table_unit"] is None else f"{r['table_unit']:.2f}"
            expected = "" if r["expected_weight"] is None else f"{r['expected_weight']:.2f}"
            diff = "" if r["weight_diff"] is None else f"{r['weight_diff'] * sign:+.2f}"
            ztag = "zebra_odd" if idx % 2 else "zebra_even"
            tags = (tag, ztag) if tag else (ztag,)
            tree.insert("", "end", values=(
                r["batch_no"], r["brand"], r["spec"], r["grade"],
                r["pieces"], r["weight"], expected, diff, table_unit, pack, poc_unit,
                status, r["reason"]), tags=tags)
        self._update_fix_metrics()

    # ---------- 共用 ----------
    def _enable_copy(self, tree, kind=None):
        """表格可直接复制：双击复制单元格，右键菜单复制单元格/选中行，Ctrl+C 复制选中行。
        kind=bal/fix 时，右键点到表头弹出该列筛选菜单。"""
        tree.bind("<Double-1>", lambda e: self._copy_cell(tree, e))
        tree.bind("<Button-3>", lambda e: self._popup_right(tree, e, kind))
        tree.bind("<Control-c>", lambda e: self._copy_selected_rows(tree))

    def _cell_value(self, tree, event):
        row = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row or not col:
            return None
        vals = tree.item(row, "values")
        idx = int(col.lstrip("#")) - 1
        if idx < 0 or idx >= len(vals):
            return None
        return "" if vals[idx] is None else str(vals[idx])

    def _copy_text(self, text):
        if text is None or text == "":
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text)

    def _copy_cell(self, tree, event):
        v = self._cell_value(tree, event)
        if v is not None:
            self._copy_text(v)
            col = tree.identify_column(event.x)
            title = ""
            try:
                title = tree.heading(col, "text") or ""
            except Exception:
                title = ""
            self._log(f"已复制{('「' + title + '」') if title else '单元格'}: {v}")

    def _selected_rows_text(self, tree):
        rows = tree.selection()
        if not rows:
            return ""
        lines = []
        for r in rows:
            vals = tree.item(r, "values")
            lines.append("\t".join("" if v is None else str(v) for v in vals))
        return "\n".join(lines)

    def _copy_selected_rows(self, tree):
        txt = self._selected_rows_text(tree)
        if txt:
            self._copy_text(txt)
            self._log(f"已复制 {len(tree.selection())} 行（Tab 分隔，可直接粘到 Excel）")

    def _popup_right(self, tree, event, kind):
        row = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row and col and kind:
            self._open_filter(tree, kind, col, event.x_root, event.y_root)
            return
        self._popup_copy(tree, event)

    def _popup_copy(self, tree, event):
        row = tree.identify_row(event.y)
        if row:
            tree.selection_set(row)
        menu = tk.Menu(tree, tearoff=0)
        menu.add_command(label="复制单元格", command=lambda: self._copy_cell(tree, event))
        menu.add_command(label="复制选中行（可粘到 Excel）",
                         command=lambda: self._copy_selected_rows(tree))
        menu.tk_popup(event.x_root, event.y_root)

    # ---------- 表头筛选 ----------
    def _filter_source(self, kind):
        if kind == "bal":
            return self.diff_rows, self._DIFF_FIELD, self.bal_filters
        if kind == "fix":
            return self.fix_rows, self._FIX_FIELD, self.fix_filters
        if kind == "req":
            return self.req_data, self._REQ_FIELD, self.req_filters
        return [], {}, {}

    @staticmethod
    def _cell_text(val):
        if val is None:
            return ""
        if isinstance(val, float):
            return f"{val:.2f}".rstrip("0").rstrip(".")
        return str(val)

    def _disp(self, kind, field, row):
        """筛选面板/比对用的展示文本；req 状态列把内部 key 映射成中文。"""
        if kind == "req" and field == "status":
            return self.REQ_STATUS_TEXT.get(row.get("status"), row.get("status") or "")
        return self._cell_text(row.get(field))

    def _open_filter(self, tree, kind, col, x, y):
        rows, fmap, filters = self._filter_source(kind)
        # identify_column 返回 "#n"，这里映射成列字段名，再查筛选字段
        if col and col.startswith("#"):
            cols = tree["columns"]
            idx = int(col.lstrip("#")) - 1
            col = cols[idx] if 0 <= idx < len(cols) else None
        field = fmap.get(col)
        if field is None:
            return
        vals = sorted({self._disp(kind, field, r) for r in rows})
        sel = filters.get(col)

        # 关闭已打开的筛选面板，避免叠层
        old = getattr(self, "_filter_pop", None)
        if old is not None and old.winfo_exists():
            old.destroy()

        pop = tk.Toplevel(self.root)
        self._filter_pop = pop
        pop.title("筛选")
        pop.transient(self.root)
        pop.resizable(False, False)
        pop.geometry(f"260x300+{x}+{y}")

        search_var = tk.StringVar()
        search = ttk.Entry(pop, textvariable=search_var)
        search.pack(fill="x", padx=10, pady=(10, 6))

        body = ttk.Frame(pop)
        body.pack(fill="both", expand=True, padx=10)
        canvas = tk.Canvas(body, highlightthickness=0, height=180)
        vsb = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>",
                   lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        all_var = tk.BooleanVar(value=(sel is None or set(vals) == sel))
        check_vars = {}

        def _apply():
            chosen = {v for v, var in check_vars.items() if var.get()}
            if not chosen or chosen == set(vals):
                filters.pop(col, None)
            else:
                filters[col] = chosen
            self._rerender(kind)

        def _toggle_all():
            for var in check_vars.values():
                var.set(all_var.get())
            _apply()

        def _toggle_one():
            states = [var.get() for var in check_vars.values()]
            all_var.set(bool(states) and all(states))
            _apply()

        def _refresh_list(*_):
            for w in inner.winfo_children():
                w.destroy()
            check_vars.clear()
            kw = search_var.get().strip()
            ttk.Checkbutton(inner, text="全部", variable=all_var,
                            command=_toggle_all).pack(anchor="w", pady=2)
            for v in vals:
                if kw and kw not in v:
                    continue
                var = tk.BooleanVar(value=(sel is None or v in sel))
                check_vars[v] = var
                ttk.Checkbutton(inner, text=v, variable=var,
                                command=_toggle_one).pack(anchor="w", pady=1)

        search_var.trace_add("write", _refresh_list)
        _refresh_list()

        btns = ttk.Frame(pop)
        btns.pack(fill="x", padx=10, pady=8)
        ttk.Button(btns, text="Clear Filter",
                   command=lambda: (filters.pop(col, None), self._rerender(kind),
                                    pop.destroy())).pack(side="left")
        ttk.Button(btns, text="关闭", command=pop.destroy).pack(side="right")
        pop.protocol("WM_DELETE_WINDOW", pop.destroy)
        pop.focus_set()

    def _toggle_filter_value(self, kind, col, v):
        rows, fmap, filters = self._filter_source(kind)
        field = fmap[col]
        vals = {self._cell_text(r.get(field)) for r in rows}
        sel = filters.get(col)
        if sel is None:
            sel = set(vals)
        if v in sel:
            sel.discard(v)
        else:
            sel.add(v)
        if not sel or sel == vals:
            filters.pop(col, None)
        else:
            filters[col] = sel
        self._rerender(kind)

    def _clear_filter(self, kind, col):
        _, _, filters = self._filter_source(kind)
        filters.pop(col, None)
        self._rerender(kind)

    def _pass_filters(self, kind, row):
        _, fmap, filters = self._filter_source(kind)
        if not filters:
            return True
        for col, sel in filters.items():
            field = fmap.get(col)
            if field is None:
                continue
            if self._disp(kind, field, row) not in sel:
                return False
        return True

    def _rerender(self, kind):
        if kind == "bal":
            self._render_diff()
        elif kind == "fix":
            self._render_fix()
        elif kind == "req":
            self._render_req()

    # ---------- 定重差方向切换 ----------
    def _toggle_fix_sign(self):
        self.fix_diff_sign.set(-self.fix_diff_sign.get())
        sign = self.fix_diff_sign.get()
        self.fix_sign_btn.configure(
            text="差方向: 应-结" if sign == -1 else "差方向: 结-应")
        self.fix_tree.heading(
            "diff", text=("重量差(应-结) ▼" if sign == -1 else "重量差(结-应) ▼"))
        self._render_fix()

    def _load_path_default(self):
        p = self.cfg.get("excel_path", "")
        if os.path.exists(p):
            self.path_var.set(p)
            self._fill_sheets(p)
            # 启动始终跟随最新日期页签；不恢复历史页签，避免跨天锁死旧日期
            self._fill_fix_sheets()
        ep = self.cfg.get("poc_export_path", "")
        if ep and os.path.exists(ep):
            self.poc_export_var.set(ep)
        rp = self._default_req_path()
        if rp:
            self.req_var.set(rp)
            self._fill_req_sheets(rp)

    def _real_path(self, p: str) -> str:
        """文件直读；目录则解析出目录内最新匹配表格。"""
        return core.resolve_source_path(dict(self.cfg, excel_path=p))

    def _fill_sheets(self, path):
        try:
            names = core.list_sheets_for(dict(self.cfg, excel_path=path))
            self.sheet_combo["values"] = names
            self._sheet_seen = list(names)
            # 未手动选页签时默认取报表里业务日期最大的一页（如 12月20日）
            if names and (not self.sheet_var.get().strip() or not self.sheet_manual):
                self.sheet_var.set(_latest_sheet_name(names))
        except Exception as e:
            self._log(f"读取页签失败: {e}")

    def _on_sheet_manual(self, *_a):
        """用户手动选日期页签：锁定所选；只有切换业务日期页签时才重新读盘解析。"""
        self.sheet_manual = True
        self._sync_cfg(save_path=False)
        self._log("[业务日期页签] 已切换业务日期页签，重新读取本地副本并解析该页（不连接 POC）")
        self.read_list(check_cloud=False, trigger="sheet", force=True)

    def _follow_latest_sheet(self) -> bool:
        """重算页签并让下拉跟随最新日期（用户手动选过历史页签时不动）。返回是否切到了新日期。
        页签直接取本地报表文件（与读表口径一致），避免 WPS 里开着的旧簿把页签带偏。"""
        try:
            # 页签同样从 E 盘本地副本枚举，避免直接打开 WPS 云盘目录里的文件
            _cfg_s = dict(self.cfg)
            _cfg_s["_wait_status_cb"] = lambda msg: self._set_cloud_wait_tip(msg, "warn")
            names = core.list_sheets(core.prepare_local_copy(_cfg_s))
        except Exception as e:
            self._log(f"页签重算失败: {e}")
            return False
        if not names:
            return False
        self.sheet_combo["values"] = names
        latest_name = _latest_sheet_name(names)
        latest = latest_name.strip()
        old = self.sheet_var.get().strip()
        self._sheet_seen = list(names)
        if self.sheet_manual:
            return False
        if old != latest:
            self.sheet_var.set(latest_name)
            self._log(f"报表日期页签已更新：{old or '空'} → {latest}")
            return True
        return False

    def _browse(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if p:
            self.path_var.set(p)
            self.sheet_manual = False      # 换数据源 = 跟最新日期
            self._fill_sheets(p)
            self.fix_sheet_var.set("")
            self._fill_fix_sheets()
            self._sync_cfg()

    def _browse_dir(self):
        d = filedialog.askdirectory(title="选择 WPS 本地同步目录")
        if d:
            self.path_var.set(d)
            self.sheet_manual = False
            self._fill_sheets(d)
            self.fix_sheet_var.set("")
            self._fill_fix_sheets()
            self._sync_cfg()

    def _pull_cloud(self):
        """取云端最新报表并重读清单。

        先比对金山文档分享链接的云端版本（fver/fsize）：本地副本落后时直接匿名下载
        最新 xlsx 到 data/cloud_cache/（不覆盖 WPS 同步目录），再重读；下载失败则回退
        扫描本地同步目录。不强制打开浏览器、不要求手动下载。
        """
        try:
            cv = core.cloud_version(self.cfg, timeout=8)
            if cv and cv.get("fsize"):
                fsize = int(cv["fsize"])
                try:
                    cur = core.resolve_source_path(self.cfg)
                    cur_size = os.path.getsize(cur)
                except Exception:
                    cur, cur_size = "", 0
                if cur_size != fsize:
                    self._log(f"[刷新最新表] 检测到云端报表更新（fver {cv.get('fver')} / {fsize} 字节，"
                              f"本地 {cur_size} 字节），正在下载最新副本…")
                    try:
                        p = core.cloud_download(
                            self.cfg, fname=cv.get("fname") or "", fver=cv.get("fver"),
                            expected_size=fsize, timeout=30)
                        self._log(f"[刷新最新表] 云端最新副本已下载：{p}")
                    except Exception as e:
                        self._log(f"[刷新最新表] 云端下载失败（回退本地扫描）: {type(e).__name__}: {e}")
        except Exception as e:
            self._log(f"[刷新最新表] 云端版本检查失败（回退本地扫描）: {type(e).__name__}: {e}")
        try:
            f = core.latest_downloaded(self.cfg)
        except Exception as e:
            self._log(f"未在同步目录找到可读报表: {e}")
            messagebox.showerror("错误", f"未在同步目录找到可读报表:\n{e}")
            return
        f = core.formal_source_path(f)      # 数据源路径只显示正式文件名，不显示 .part
        self.path_var.set(f)
        # 页签填充失败不阻断重读：刷新后必须自动读表并刷新表格，无需再点读取清单
        try:
            self.sheet_manual = False      # 点「刷新最新表」= 明确要跟最新日期
            self._fill_sheets(f)
            # 新表页签刷新后，默认取业务日期最大的一页（如 12月20日），不沿用旧日期页签
            names = list(self.sheet_combo["values"])
            if names:
                self.sheet_var.set(_latest_sheet_name(names))
            self.fix_sheet_var.set("")
            self._fill_fix_sheets()
        except Exception as e:
            self._log(f"页签刷新提示: {e}")
        self._sync_cfg(save_path=False)
        self.read_list(check_cloud=False, trigger="manual", force=True)
        self._update_cloud_badges()
        try:
            mt_s = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(os.path.getmtime(f)))
            self._log(f"已读取最新同步表: {f}（更新于 {mt_s}，页签 {self.cfg.get('_resolved_sheet', '')}）")
        except Exception:
            self._log(f"已读取最新同步表: {f}（页签 {self.cfg.get('_resolved_sheet', '')}）")

    def _sync_cfg(self, save_path: bool = True):
        path = self.path_var.get().strip()
        # 数据源路径只允许正式文件名：历史上可能被写成 xxx.xlsx.part.xlsx，这里自动清洗
        if path and core.is_part_path(path):
            formal = core.formal_source_path(path)
            self._log(f"[数据源] 路径是云盘 .part 临时文件，已自动改回正式文件名：{path} → {formal}")
            path = formal
            try:
                self.path_var.set(path)
            except Exception:
                pass
        # 自动读取（read_list）触发时不覆盖数据源目录/文件配置：否则解析出的
        # 具体文件路径会被写回，把目录扫描固化成某个旧副本。仅浏览/拉取时更新。
        if save_path and path and os.path.exists(path):
            self.cfg["excel_path"] = path
        elif self.cfg.get("excel_path") and core.is_part_path(self.cfg.get("excel_path")):
            self.cfg["excel_path"] = core.formal_source_path(self.cfg.get("excel_path"))
        want = self.sheet_var.get().strip()
        if want:
            try:
                names = core.list_sheets_for(dict(self.cfg, excel_path=path))
                if any(s.strip() == want for s in names):
                    self.cfg["sheet_name"] = want
                else:
                    # 旧日期页签已不在最新表内：不落盘过期日期，避免下次按旧页签找错副本
                    self.cfg["sheet_name"] = ""
            except Exception:
                self.cfg["sheet_name"] = want
        else:
            self.cfg["sheet_name"] = ""
        ep = self.poc_export_var.get().strip()
        if ep and os.path.exists(ep):
            self.cfg["poc_export_path"] = ep
        rp = self.req_var.get().strip()
        if self._valid_req_path(rp):
            self.cfg["req_path"] = rp
        self._save_cfg()

    def _save_cfg(self):
        """路径/页签选择持久化到配置文件；保存失败只记日志，不影响读取。

        页签不持久化：落盘时 sheet_name 强制置空，重启后默认最新日期页签，
        避免把当前历史页签写回配置、下次启动锁死旧日期。会话内存里仍保留
        当前下拉选择，供本次读取使用。
        """
        try:
            c = dict(self.cfg)
            c["sheet_name"] = ""
            core.save_config(c)
        except Exception as e:
            self._log(f"配置保存失败: {e}")

    def _save_col_widths(self):
        """记录清单各列宽到配置，下次打开沿用；拖动列宽松开后触发。"""
        try:
            w = {c: int(self.tree.column(c, "width")) for c in self.tree["columns"]}
            self.cfg["col_widths"] = w
            core.save_config(dict(self.cfg, sheet_name=""))
        except Exception:
            pass

    # ---------- 单据方向切换：防抖 + 后台线程加载 + POC 页面就绪 ----------
    _DIR_SWITCH_DEBOUNCE_MS = 350

    def _dir_title(self, key):
        return core.DIRECTIONS.get(key, key)

    def _poc_list_for_direction(self, key):
        """方向 → 需要先打开并就绪的 POC 列表页名；all 无单一列表页返回空串。"""
        cfg = self.cfg or {}
        if key == "outbound":
            return str(cfg.get("list_window_name") or "原料领用出库列表")
        if key in ("inbound_purchase", "inbound_mixed"):
            return "原料采购入库列表"
        if key == "inbound_transfer":
            return "原料其它入库列表"
        return ""

    def _auto_open_poc_on_dir(self):
        """『切换方向时自动打开 POC 列表』开关（默认关闭）。关闭时方向切换只读本地清单。"""
        try:
            return bool(self.auto_open_list_on_dir_var.get())
        except Exception:
            return bool(self.cfg.get("auto_open_poc_list_on_dir", False))

    def _dir_loading_text(self, list_name):
        auto_open = self._auto_open_poc_on_dir()
        if not auto_open:
            return "正在加载本地清单…"
        if list_name:
            return f"正在切换并加载{list_name}…"
        return "正在切换并加载全部出入库清单…"

    def _dir_exec_buttons(self):
        names = ("run_btn", "adj_btn", "auto_run_btn", "mark_btn", "recon_btn",
                 "clean_btn", "retry_btn", "fetch_btn", "auto_stop_btn")
        return [getattr(self, n, None) for n in names]

    def _set_dir_switch_ui(self, busy, list_name="", lock_options=True):
        """切换加载期间：方向单选/录入类型下拉/执行按钮置灰，显示加载提示；完成后恢复。
        lock_options=False（防抖等待期）：执行按钮立即置灰，方向单选暂不置灰以便连续快点只执行最后一次。"""
        def _apply():
            try:
                st = "disabled" if busy else "normal"
                if lock_options:
                    for rb in (self._dir_radios or {}).values():
                        try:
                            rb.configure(state=st)
                        except Exception:
                            pass
                    try:
                        self.record_combo.configure(state="disabled" if busy else "readonly")
                    except Exception:
                        pass
                if busy:
                    for b in self._dir_exec_buttons():
                        if b is not None:
                            try:
                                b.configure(state="disabled")
                            except Exception:
                                pass
                    self._dir_switch_loading_var.set(self._dir_loading_text(list_name))
                    try:
                        self.root.configure(cursor="watch")
                    except Exception:
                        pass
                else:
                    # 恢复执行按钮（补平/重跑失败按各自既有业务状态恢复）
                    for n in ("auto_run_btn", "mark_btn", "recon_btn", "clean_btn", "fetch_btn"):
                        b = getattr(self, n, None)
                        if b is not None:
                            try:
                                b.configure(state="normal")
                            except Exception:
                                pass
                    try:
                        rb_run = getattr(self, "run_btn", None)
                        if rb_run is not None:
                            rb_run.configure(state="disabled" if getattr(self, "poc_state", "") == "fail" else "normal")
                    except Exception:
                        pass
                    try:
                        if hasattr(self, "_update_adjust_buttons"):
                            self._update_adjust_buttons()
                    except Exception:
                        pass
                    try:
                        has_fail = bool(any((self._adjust_fail_plan or {}).values()))
                        if getattr(self, "retry_btn", None) is not None:
                            self.retry_btn.configure(state="normal" if has_fail else "disabled")
                    except Exception:
                        pass
                    self._dir_switch_loading_var.set("")
                    try:
                        self.root.configure(cursor="")
                    except Exception:
                        pass
            except Exception as e:
                try:
                    self._log(f"[方向切换] 刷新界面控件状态失败: {e}")
                except Exception:
                    pass
        if threading.current_thread() is threading.main_thread():
            _apply()
        else:
            self._ui(_apply)

    def _on_dir_change(self, _event=None):
        """方向单选变化：防抖（只执行最后一次选择），切到具体方向时把录入类型一起带过去；
        立即标记切换中（暂停自动刷新、不阻塞界面），防抖结束后只从内存全量缓存按方向过滤，
        绝不重新打开/解析 Excel、不复制文件、不连接/导航/查询 POC；仅当
        『切换方向时自动打开 POC 列表』显式勾选时才在内存渲染后异步做旧 POC 联动。"""
        d = self.direction.get()
        for title, (key, _kinds) in RECORD_TYPES.items():
            if key == d:
                self.record_dir.set(title)
                break
        if self._dir_switch_after_id is not None:
            try:
                self.root.after_cancel(self._dir_switch_after_id)
            except Exception:
                pass
            self._dir_switch_after_id = None
        self._dir_switch_gen += 1
        gen = self._dir_switch_gen
        self._dir_switching = True          # 切换期间暂停自动刷新（含防抖等待）
        auto_open = self._auto_open_poc_on_dir()
        list_name = self._poc_list_for_direction(d) if auto_open else ""
        title = self._dir_title(d)
        # 防抖等待期间仍可继续点选其他方向；执行按钮立即置灰，但方向单选不锁，只执行最后一次选择
        self._set_dir_switch_ui(True, list_name, lock_options=False)
        self._update_status_bar()
        if auto_open:
            self._log(f"[方向切换] 选中『{title}』→ 目标页面={list_name or '全部出入库（无单一列表页）'}"
                      f"；防抖 {self._DIR_SWITCH_DEBOUNCE_MS}ms（数据仅内存过滤）")
        else:
            self._log(f"[方向切换] 选中『{title}』：仅内存过滤，不读盘/不碰 POC；"
                      f"防抖 {self._DIR_SWITCH_DEBOUNCE_MS}ms")
        self._dir_switch_after_id = self.root.after(
            self._DIR_SWITCH_DEBOUNCE_MS, lambda g=gen, dd=d: self._start_dir_switch(g, dd))

    def _on_record_dir_change(self, _event=None):
        """录入类型下拉变化：同步单据方向，让清单显示与要录的类型一致。"""
        key = RECORD_TYPES.get(self.record_dir.get(), ("outbound",))[0]
        if self.direction.get() != key:
            self.direction.set(key)
            self._on_dir_change()

    def _tag_row_directions(self, rows):
        """给全量内存记录打方向标记（只加字段，不改变原有业务字段）。"""
        for r in rows or []:
            k = r.get("kind")
            if k in ("领用", "转出"):
                r["direction"] = "outbound"
            elif k == "purchase":
                r["direction"] = "inbound_purchase"
            elif k == "transfer":
                r["direction"] = "inbound_transfer"
        return rows

    def _filter_rows_by_direction(self, direction):
        """只对内存全量缓存按方向过滤，不读盘、不打开/解析 Excel。"""
        all_rows = getattr(self, "_all_rows", None) or []
        if direction == "all":
            return list(all_rows)
        kinds = {
            "inbound_mixed": ("purchase", "transfer"),
            "inbound_purchase": ("purchase",),
            "inbound_transfer": ("transfer",),
            "outbound": ("领用", "转出"),
        }.get(direction)
        if not kinds:
            return []
        return [r for r in all_rows if r.get("kind") in kinds]

    @staticmethod
    def _rows_kind_brief(rows):
        c = {"purchase": 0, "transfer": 0, "领用": 0, "转出": 0}
        for r in rows or []:
            k = r.get("kind")
            if k in c:
                c[k] += 1
        return f"采购 {c['purchase']} / 调拨转入 {c['transfer']} / 领用 {c['领用']} / 转出 {c['转出']}"

    @staticmethod
    def _norm_sig(sig):
        if not sig:
            return None
        try:
            return (os.path.abspath(str(sig.get("source_path") or "")),
                    int(sig.get("source_mtime_ns") or 0), int(sig.get("source_size") or 0))
        except Exception:
            return None

    def _cfg_snapshot_for_switch(self, auto_open):
        """主线程读取 Tk 变量快照，供可选的后台 POC 页面检测线程使用。"""
        path = self.path_var.get().strip()
        if path and core.is_part_path(path):
            path = core.formal_source_path(path)
        sheet = self.sheet_var.get().strip()
        ep = self.poc_export_var.get().strip()
        rp = self.req_var.get().strip()
        try:
            import copy as _copy
            snap_cfg = _copy.deepcopy(dict(self.cfg))
        except Exception:
            snap_cfg = dict(self.cfg)
        if snap_cfg.get("excel_path") and core.is_part_path(snap_cfg.get("excel_path")):
            snap_cfg["excel_path"] = core.formal_source_path(snap_cfg.get("excel_path"))
        if path and os.path.exists(path):
            snap_cfg["excel_path"] = path
        snap_cfg["sheet_name"] = sheet
        snap_cfg["auto_open_poc_list_on_dir"] = auto_open
        if ep and os.path.exists(ep):
            snap_cfg["poc_export_path"] = ep
        if rp and self._valid_req_path(rp):
            snap_cfg["req_path"] = rp
        return snap_cfg

    def _load_all_rows_from_disk(self, trigger="manual"):
        """从 E 盘本地副本重新解析整份报表（全部方向一次性加载到内存）。
        仅启动/切换业务日期页签/手动刷新最新表/检测到源文件修改时间+大小变化时调用。"""
        t0 = time.perf_counter()
        self._log_source()          # 准备/复用 E 盘本地副本，并记录源与副本信息
        read_cfg = dict(self.cfg)
        read_cfg["_wait_status_cb"] = lambda msg: self._set_cloud_wait_tip(msg, "warn")
        if trigger == "auto":
            # 自动刷新严格本地解析：禁止回退 COM（COM/消息泵只留给自动化线程）
            read_cfg["_no_com"] = True
        try:
            all_rows = core.read_all_rows(read_cfg)
        except Exception as _re:
            if isinstance(_re, core.CloudFileBusyError) or core.is_transient_fs_error(_re):
                self._set_cloud_wait_tip(str(_re)[:160], "err")
            raise
        self._set_cloud_wait_tip("")
        if trigger == "auto":
            self.cfg["_resolved_sheet"] = read_cfg.get("_resolved_sheet", "")
            self.cfg["_sheet_hit"] = read_cfg.get("_sheet_hit", True)
        self._tag_row_directions(all_rows)
        # 云端更新/报表刷新会重建清单：任何新解析的行在完成下一次实时 POC 核对前一律「待核对」，
        # 禁止默认「新增」，也禁止拿旧缓存明细直接判定开单。
        for _x in (all_rows or []):
            _x["record_state"] = "待核对"
            _x["run_category"] = ""
            _x["pre_state"] = ""
        self._fresh_compare_done = None
        self._all_rows = list(all_rows or [])
        try:
            self._analyze_brands(self._all_rows, interactive=(trigger != "auto"))
        except Exception as _be:
            self._log(f"[品牌] 分析异常（已跳过，不影响读盘）：{type(_be).__name__}: {_be}")
        self._data_loaded = True
        meta = core.local_copy_status(self.cfg)
        if meta.get("source_path"):
            self._src_path = os.path.abspath(meta.get("source_path"))
            self._last_mtime = meta.get("source_mtime")
            self._src_size = meta.get("source_size")
            self._src_sig = {
                "source_path": self._src_path,
                "source_mtime_ns": meta.get("source_mtime_ns"),
                "source_size": meta.get("source_size"),
            }
        else:
            try:
                sig = core.source_signature(self.cfg)
                self._src_path = sig.get("source_path")
                self._last_mtime = sig.get("source_mtime")
                self._src_size = sig.get("source_size")
                self._src_sig = sig
            except Exception:
                pass
        self._load_count += 1
        self._last_load_elapsed = time.perf_counter() - t0
        self._log(f"[读盘解析] 已一次性加载全部方向 {len(self._all_rows)} 条到内存（{self._rows_kind_brief(self._all_rows)}）；"
                  f"解析对象=E 盘本地副本；耗时 {self._last_load_elapsed:.2f}s")
        return self._all_rows, self._last_load_elapsed

    def _apply_memory_filter_and_render(self, direction=None, log_label=None, log=True):
        """只从内存缓存过滤并刷新表格/指标卡；不读盘、不解析文件、不碰 POC。"""
        t0 = time.perf_counter()
        d = direction or self.direction.get()
        if not getattr(self, "_data_loaded", False):
            return [], 0.0
        rows = self._filter_rows_by_direction(d)
        self.rows = rows
        try:
            self._backfill_supplier()
        except Exception:
            pass
        self._render()
        elapsed = time.perf_counter() - t0
        self._last_read_source = "cache"
        if log:
            self._log(f"[{log_label or '本地过滤'}] 来自缓存（内存过滤，未读盘/未解析 Excel）："
                      f"『{self._dir_title(d)}』{len(rows)} 条，耗时 {elapsed * 1000:.0f} ms")
        return rows, elapsed

    def _start_source_check_async(self, mode="auto", d=None, gen=None):
        """后台线程检查真实源文件的 修改时间+大小 签名，不阻塞界面/方向切换。
        mode='switch' 发现变化后提示『数据已变更，是否重新加载』；mode='auto' 静默重读或内存重过滤。"""
        if getattr(self, "_source_check_busy", False):
            return
        try:
            snap_cfg = dict(self.cfg)
            p = self.path_var.get().strip()
            if p and core.is_part_path(p):
                p = core.formal_source_path(p)
            if p and os.path.exists(p):
                snap_cfg["excel_path"] = p
            snap_cfg["sheet_name"] = self.sheet_var.get().strip()
        except Exception:
            snap_cfg = dict(self.cfg)
        self._source_check_busy = True
        self._pending_source_check = None
        load_gen = getattr(self, "_load_count", 0)

        def _run():
            sig, err = None, ""
            try:
                sig = core.source_signature(snap_cfg, fast=True)
            except Exception as e:
                err = f"{type(e).__name__}: {e}"
            # 后台线程只写结果；Tk 回调由主线程轮询，避免跨线程操作 Tk
            self._pending_source_check = (mode, d, gen, sig, err, load_gen)

        threading.Thread(target=_run, daemon=True).start()

        def _poll():
            if getattr(self, "_pending_source_check", None) is None:
                try:
                    if self.root.winfo_exists():
                        self.root.after(50, _poll)
                except Exception:
                    self._source_check_busy = False
                return
            res = self._pending_source_check
            self._pending_source_check = None
            m, dd, g, sg, er, lg = res
            self._on_source_check_done(m, dd, g, sg, er, lg)

        self.root.after(50, _poll)

    def _on_source_check_done(self, mode, d, gen, sig, err, load_gen=None):
        """主线程：处理后台文件变更检测结果。文件未变化时绝不读盘解析。"""
        self._source_check_busy = False
        if load_gen is not None and load_gen != getattr(self, "_load_count", 0):
            # 检测期间已经重新读盘过：该结果已过时，丢弃避免重复加载
            return
        if err:
            if err != getattr(self, "_last_source_check_err", ""):
                self._last_source_check_err = err
                if mode == "switch":
                    self._log(f"[方向切换] 后台文件变更检测暂不可用（不影响当前内存展示）: {err}")
            return
        self._last_source_check_err = ""
        loaded = self._norm_sig(self._src_sig)
        if not loaded:
            return
        if self._norm_sig(sig) == loaded:
            if mode == "auto":
                self._apply_memory_filter_and_render(
                    self.direction.get(), log_label="自动刷新文件未变化", log=True)
            return
        if mode == "switch":
            if gen is not None and gen != self._dir_switch_gen:
                return
            if self._poc_automation_busy() or getattr(self, "_dir_switching", False):
                # POC 任务/切换进行中先不打断，保留旧签名，下次自动刷新或切换会再次检测
                return
            if self._norm_sig(sig) == self._norm_sig(self._dismissed_sig):
                return
            try:
                yes = messagebox.askyesno(
                    "数据已变更",
                    "数据已变更，是否重新加载？\n\n检测到源文件的修改时间或大小与当前内存缓存不一致。\n"
                    "选择『否』将继续使用当前内存数据（之后不会再重复提示同一版本）。",
                    parent=self.root)
            except Exception:
                yes = False
            if yes:
                self._log("[方向切换] 检测到源文件修改时间/大小变化 → 重新读盘加载（仅此情况重新解析 Excel）")
                self._follow_latest_sheet()
                self.read_list(check_cloud=False, trigger="manual", force=True)
            else:
                self._dismissed_sig = dict(sig or {})
                self._log("[方向切换] 检测到源文件更新，已选择暂不重新加载；继续使用当前内存缓存")
        elif mode == "auto":
            # 自动刷新严格隔离：POC 自动化/读取/切换进行中一律跳过；且只允许更新本地清单与指标卡，
            # 绝不触碰 POC 窗口、不切前台、不触发 OCR/点击。
            if self._poc_automation_busy() or getattr(self, "_dir_switching", False):
                return
            self._log("[自动刷新] 检测到源文件修改时间/大小变化 → 重新读盘加载（仅本地）")
            self._follow_latest_sheet()
            self.read_list(check_cloud=False, trigger="auto", force=True)

    def _start_dir_switch(self, gen, d):
        """防抖结束：代数仍是最新才真正切换。
        方向切换只做内存过滤 + 刷新界面（目标 <0.2s），绝不重新打开/解析 Excel、不复制文件、
        不连接/导航/查询 POC；文件变更检测另起后台线程，不阻塞切换。"""
        if gen != self._dir_switch_gen:
            return
        self._dir_switch_after_id = None
        auto_open = self._auto_open_poc_on_dir()
        list_name = self._poc_list_for_direction(d) if auto_open else ""
        title = self._dir_title(d)
        if not self._data_loaded:
            self._dir_switching = False
            self._set_dir_switch_ui(False)
            self._log(f"[方向切换] 内存中暂无报表数据，未切换『{title}』；请先启动读取或手动点『刷新最新表』")
            self._update_status_bar()
            return
        self._set_dir_switch_ui(True, list_name)
        # 只取内存全量缓存，按方向过滤；不调用 core.read_rows/read_all_rows，不碰文件
        try:
            rows = self._filter_rows_by_direction(d)
            res = {
                "gen": gen, "d": d, "title": title, "list_name": list_name,
                "auto_open": auto_open, "poc_skipped": not (auto_open and bool(list_name)),
                "poc_ok": True, "poc_info": {}, "poc_error": "",
                "rows": rows, "rows_err": "", "rows_reused": True, "from_cache": True,
                "check_source": True, "t0": time.perf_counter(), "elapsed": 0.0,
                "entry_warnings": [],
            }
        except Exception as e:
            res = {
                "gen": gen, "d": d, "title": title, "list_name": list_name,
                "auto_open": auto_open, "poc_skipped": True,
                "poc_ok": True, "poc_info": {}, "poc_error": "",
                "rows": None, "rows_err": f"{type(e).__name__}: {e}", "rows_reused": True,
                "from_cache": True, "check_source": False, "elapsed": 0.0,
                "entry_warnings": [],
            }
            self._on_dir_switch_done(res)
            return
        if auto_open and list_name:
            # 仅当用户显式勾选旧的『切换方向时自动打开 POC 列表』时才异步检测 POC 页面；
            # 数据仍用传入的内存过滤结果，worker 不再读取 Excel。
            snap_cfg = self._cfg_snapshot_for_switch(auto_open)
            t = threading.Thread(
                target=self._com_thread(self._dir_switch_worker, "方向切换"),
                args=(gen, d, title, list_name, snap_cfg, rows), daemon=True)
            t.start()
        else:
            self._on_dir_switch_done(res)

    def _dir_switch_worker(self, gen, d, title, list_name, snap_cfg, preloaded_rows=None):
        """可选后台线程（仅在勾选『切换方向时自动打开 POC 列表』时启动）：
        只做 POC 页面就绪检测；数据永远使用主线程传入的内存过滤结果，不读取/解析 Excel。"""
        t0 = time.perf_counter()
        auto_open = bool(snap_cfg.get("auto_open_poc_list_on_dir", False))
        poc_skipped = not (auto_open and bool(list_name))
        poc_ok, poc_info, poc_error = True, {}, ""
        entry_warnings = []
        if auto_open and list_name:
            try:
                from poc_outbound import PocClient, ANCHORS, ListPageNotReadyError
                rt = dict(snap_cfg.get("runtime") or {})
                rt["dry_run"] = True          # 只做页面切换/就绪检测，不保存不录入
                client = PocClient(rt, ANCHORS, full_cfg=snap_cfg)
                client.page_log = self._log
                client.attach()
                try:
                    poc_info = client.ensure_list_page(
                        list_name, timeout=15.0, retries=3, allow_reuse=True,
                        reuse_ttl=float(PocClient.LIST_PAGE_READY_TTL), log=self._log,
                        raise_on_fail=True)
                except ListPageNotReadyError as e:
                    poc_ok = False
                    poc_error = str(e)
                    poc_info = dict(e.info or {})
                entry_warnings = list(getattr(client, "entry_template_warnings", []) or [])
            except Exception as e:
                poc_ok = False
                poc_error = f"连接/切换 POC 页面失败：{type(e).__name__}: {e}"
                poc_info = {"ok": False, "list_name": list_name, "reason": poc_error}
                self._log(f"[方向切换] 目标页面={list_name} 就绪结果=失败（{poc_error}）")
        rows = preloaded_rows if preloaded_rows is not None else self._filter_rows_by_direction(d)
        res = {"gen": gen, "d": d, "title": title, "list_name": list_name,
               "auto_open": auto_open, "poc_skipped": poc_skipped,
               "poc_ok": poc_ok, "poc_info": poc_info, "poc_error": poc_error,
               "rows": rows, "rows_err": "", "rows_reused": True, "from_cache": True,
               "check_source": True, "t0": t0,
               "entry_warnings": entry_warnings,
               "elapsed": round(time.perf_counter() - t0, 3)}
        self._ui(lambda r=res: self._on_dir_switch_done(r))
        return res

    def _on_dir_switch_done(self, res):
        """主线程：切换完成收尾（过时的旧选择结果直接丢弃，不覆盖当前方向）。
        默认仅内存过滤：不读盘、不复制文件、不标记/不拦截 POC 页面未就绪，也不触发任何 POC 操作。"""
        gen = res.get("gen")
        if gen != self._dir_switch_gen:
            self._log(f"[方向切换] 丢弃过时结果：『{res.get('title')}』（代数 {gen} ≠ 最新 {self._dir_switch_gen}）")
            return
        self._dir_switching = False
        d = res.get("d")
        title = res.get("title") or self._dir_title(d)
        list_name = res.get("list_name") or ""
        auto_open = bool(res.get("auto_open", self._auto_open_poc_on_dir()))
        poc_skipped = bool(res.get("poc_skipped", not auto_open)) or (not auto_open)
        poc_ok = True if poc_skipped else bool(res.get("poc_ok"))
        poc_info = res.get("poc_info") or {}
        poc_error = res.get("poc_error") or ""
        rows = res.get("rows")
        rows_err = res.get("rows_err") or ""
        from_cache = bool(res.get("rows_reused") or res.get("from_cache"))
        elapsed = float(res.get("elapsed") or 0.0)
        rec = {
            "ts": time.strftime("%Y-%m-%d %H:%M:%S"), "direction": d, "title": title,
            "target_page": list_name if auto_open else "",
            "elapsed": elapsed,
            "elapsed_ms": round(elapsed * 1000, 1),
            "source": "cache" if from_cache else "disk",
            "from_cache": from_cache,
            "retries": int(poc_info.get("retries") or 0) if auto_open else 0,
            "ready": bool(poc_ok), "reused": bool(poc_info.get("reused")),
            "poc_skipped": bool(poc_skipped),
            "reason": rows_err if poc_skipped else (poc_error or poc_info.get("reason") or rows_err),
        }
        self._dir_switch_log.append(rec)
        if len(self._dir_switch_log) > 100:
            self._dir_switch_log = self._dir_switch_log[-100:]
        if poc_skipped:
            # 方向切换不碰 POC：清掉历史遗留的“方向未就绪”标记，避免误拦开始录入
            self._page_not_ready_dirs.pop(d, None)
            if rows is not None:
                self._dir_load_cache[d] = {"ts": time.time(), "rows": rows, "list_name": "",
                                            "source": "cache" if from_cache else "disk"}
        elif poc_ok:
            self._page_not_ready_dirs.pop(d, None)
            if rows is not None:
                self._dir_load_cache[d] = {"ts": time.time(), "rows": rows, "list_name": list_name,
                                            "source": "cache" if from_cache else "disk"}
        else:
            self._page_not_ready_dirs[d] = {"reason": poc_error, "ts": time.time()}
        # 无论 POC 页面是否就绪都恢复界面控件（不允许卡在置灰状态）
        self._set_dir_switch_ui(False)
        self._update_status_bar()
        if rows_err:
            self._log(f"[方向切换] 『{title}』本地清单过滤失败：{rows_err}")
            try:
                self.stat_var.set(f"读表失败：{rows_err}")
            except Exception:
                pass
        elif rows is not None:
            self.rows = rows
            try:
                # 切换不读 POC 导出、不碰 POC；poc_stock 等沿用启动/读盘时缓存
                self._backfill_supplier()
                self._render()
            except Exception as e:
                self._log(f"[方向切换] 刷新清单界面出错: {type(e).__name__}: {e}")
            t0 = res.get("t0")
            if t0 is not None:
                elapsed = max(time.perf_counter() - float(t0), 0.0)
            rec["elapsed"] = round(elapsed, 4)
            rec["elapsed_ms"] = round(elapsed * 1000, 1)
            src_txt = (f"来自缓存（仅内存过滤，未读盘/未解析 Excel，耗时 {elapsed * 1000:.0f} ms）"
                       if from_cache else f"重新读盘（耗时 {elapsed * 1000:.0f} ms）")
            self._log(f"[方向切换] 完成：『{title}』{len(rows)} 条；{src_txt}"
                      + ("；未操作 POC" if poc_skipped else ""))
        if res.get("check_source"):
            self._start_source_check_async("switch", d=d, gen=gen)
        if poc_skipped:
            return
        if poc_ok:
            self._log(f"[方向切换] 『{title}』目标页面={list_name or '全部出入库（无单一列表页）'} 就绪 ✔ "
                      f"（等待耗时={elapsed:.2f}s 重试次数={int(poc_info.get('retries') or 0)} 就绪结果=成功）")
            ew = list(res.get("entry_warnings") or [])
            if ew:
                names = "、".join(ew)
                self._log(f"[入口模板提醒] {names} 连续多次仅靠图标模板匹配才命中，建议补一张新模板图"
                          f"（放入 templates/<入口名>.png）")
                try:
                    messagebox.showinfo(
                        "该入口建议补一张新模板图",
                        f"入口『{names}』连续多次只能靠图标模板匹配命中（接口/OCR 未命中）。\n"
                        "建议重新截取该入口（图标+文字）覆盖 templates 目录下同名 png，无需改代码。")
                except Exception:
                    pass
        else:
            self._log(f"[方向切换] 『{title}』就绪结果=失败：{poc_error}；已中止本次方向任务，禁止开始录入。"
                      f"（目标页面={list_name or '无'} 等待耗时={elapsed:.2f}s 重试次数={int(poc_info.get('retries') or 0)}）")
            try:
                messagebox.showwarning(
                    "列表页未就绪，已中止本次方向任务",
                    f"{poc_error}\n\n当前方向『{title}』已标记为未就绪，禁止开始录入；"
                    "请确认 POC 已打开并登录后，重新点选该方向重试。")
            except Exception:
                pass

    # ---------- 清单读取 ----------
    def _log_source(self):
        """准备/复用 E 盘本地临时副本并记录数据源信息（仅读盘触发时调用）。
        云盘文件被 WPS/同步进程占用或仍在下载（.part）时：等待 2 秒重试最多 5 次，
        期间状态栏提示「等待云盘下载完成」；数据源只显示正式文件名，不显示 .part。"""
        try:
            # 先按源文件修改时间+大小准备/复用 E 盘本地副本，再一次解析本地副本
            cfg_copy = dict(self.cfg)
            cfg_copy["_wait_status_cb"] = lambda msg: self._set_cloud_wait_tip(msg, "warn")
            copy_path = core.prepare_local_copy(cfg_copy)
            self._set_cloud_wait_tip("")
            meta = core.local_copy_status(self.cfg)
            src = core.formal_source_path(meta.get("source_path") or "")
            reused = bool(meta.get("reused"))
            copy_txt = ("复用 E 盘本地副本（源文件修改时间+大小未变化，未重复复制）"
                        if reused else "已按源文件修改时间+大小复制到 E 盘本地副本")
            if core.is_cloud_cache_path(src):
                cm = core.cloud_cache_meta()
                self._log(f"数据源：云端最新副本「{src}」（fver {cm.get('fver', '?')} / {cm.get('fsize', '?')} 字节）；"
                          f"解析对象：{copy_path}（{copy_txt}）")
            else:
                self._log(f"数据源：{src}；解析对象：{copy_path}（{copy_txt}；mtime="
                          f"{time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(float(meta.get('source_mtime') or 0)))} / "
                          f"{meta.get('source_size', '?')} 字节）")
        except Exception as e:
            self._log(f"数据源定位/准备本地副本失败: {type(e).__name__}: {e}")
            raise

    def read_list(self, check_cloud: bool = True, trigger: str = "manual", force: bool = None):
        """读取本地 Excel 报表清单（全方向一次性加载到内存）。

        触发口径：
          startup —— 启动：读 E 盘本地副本并解析全部方向到内存；绝不连接/切换/查询 POC；
          sheet   —— 切换业务日期页签：重新解析 E 盘本地副本的所选页（源未变化不重复复制）；
          manual  —— 用户手动点「刷新最新表/读取清单」：重新读盘解析；
          auto    —— 自动刷新：只有源文件修改时间/大小变化才重新读盘，否则仅内存过滤刷新。
        """
        if trigger == "auto" and self._poc_automation_busy():
            self._log("[自动刷新] POC 自动化/读取进行中，本次自动刷新跳过（不触碰 POC）")
            return
        if trigger == "auto" and force is None:
            force = False
        elif force is None:
            force = trigger in ("startup", "manual", "sheet")
        if trigger == "auto" and not force:
            try:
                sig = core.source_signature(self.cfg, fast=True)
            except Exception as e:
                self._log(f"[自动刷新] 源文件变更检测失败（保留当前内存数据）: {type(e).__name__}: {e}")
                return
            if self._data_loaded and self._norm_sig(sig) == self._norm_sig(self._src_sig):
                self._apply_memory_filter_and_render(
                    self.direction.get(), log_label="自动刷新文件未变化", log=True)
                return
            force = True
        # 读表前校准日期页签：没手动选历史页签时跟到最新（60 秒节流，避免频繁开簿）
        if trigger != "auto":
            try:
                import time as _t
                now = _t.time()
                if now - getattr(self, "_sheet_check_ts", 0) > 60:
                    self._sheet_check_ts = now
                    self._follow_latest_sheet()
            except Exception:
                pass
        self._sync_cfg(save_path=False)
        try:
            all_rows, load_elapsed = self._load_all_rows_from_disk(trigger)
            d = self.direction.get()
            self.rows = self._filter_rows_by_direction(d)
        except Exception as e:
            # 超过重试次数明确报错：只写日志 + 状态栏红字提示，绝不弹阻塞式错误框卡住界面
            busy = isinstance(e, core.CloudFileBusyError) or core.is_transient_fs_error(e)
            self._log(f"读表失败: {e}")
            self._set_cloud_wait_tip(
                ("等待云盘下载完成失败：" if busy else "读表失败：") + str(e).replace("\n", " ")[:140], "err")
            return
        self._ensure_poc_stock()
        self._backfill_supplier()
        self._render()
        self._cache_src_mtime()
        if trigger == "auto":
            # 自动刷新：只刷新本地 Excel 清单数据，不连接 POC、不回读、不比对
            self._log(f"[自动刷新] 检测到源文件修改时间/大小变化 → 重新读盘解析全部 {len(all_rows)} 条"
                      f"（耗时 {load_elapsed:.2f}s；未连接 POC、未触发比对）；当前方向 {len(self.rows)} 条")
            # 云端更新后清单已重建：全部行状态置「待核对」，禁止默认新增/沿用旧明细缓存；
            # 在下次实时核对完成前不允许据此开单（开始录入会自动强制实时查重）。
            for _x in self.rows:
                _x["record_state"] = "待核对"
            self._fresh_compare_done = None
            self._render()
            self._log(f"[状态重置] 云端更新导致清单重建：当前 {len(self.rows)} 行已全部置为「待核对」；"
                      "已忽略旧缓存状态，需重新实时核对 POC 后才能开单")
        elif trigger == "startup":
            if bool(self.cfg.get("auto_connect_poc", False)) and self.auto_connect_var.get():
                # 不在读表瞬间立刻抢 POC：先让 _check_resume_tasks 弹完续跑选项（若有），
                # 用户选完/关掉续跑窗后再由 _run_pending_startup_annotate 自动连接比对
                self._pending_startup_annotate = True
                self._log("[启动] 已勾选『启动后自动连接 POC』；等待断点续跑检查完成后再连接 POC 比对已录明细…")
                try:
                    self.root.after(3200, self._run_pending_startup_annotate)
                except Exception:
                    self._run_pending_startup_annotate()
            else:
                self._log("[启动] 仅读取 E 盘本地副本的 Excel 报表；未勾选『启动后自动连接 POC』，不连接 POC。"
                          "需要核对请手动点『比对 POC 已录』或『开始录入』")
        elif trigger == "sheet":
            self._log(f"[业务日期页签] 已重新读盘解析全部 {len(all_rows)} 条（源未变化不重复复制）；"
                      f"当前页签 {self.cfg.get('_resolved_sheet', '')} / 当前方向 {len(self.rows)} 条；未连接 POC")
        else:
            # manual：只有勾选「自动比对 POC」时才自动比对，未勾选则完全不碰 POC
            if self.auto_mark_var.get():
                self.auto_annotate()
            else:
                self._log("[读取完成] 『自动比对 POC』未勾选，未连接 POC；需要核对请手动点『比对 POC 已录』或『开始录入』")
        if check_cloud:
            # 云端版本比对是网络请求（最多 6 秒），放后台线程，避免卡住启动/读表界面
            threading.Thread(target=self._check_cloud_freshness, daemon=True).start()

    @staticmethod
    def _nb(v):
        return re.sub(r"\s+", "", str(v or "")).upper()

    def _grade_eq_local(self, g1, g2):
        a, b = self._nb(g1), self._nb(g2)
        if a == b:
            return True
        return a.lstrip("试") == b.lstrip("试") or a.rstrip("过") == b.rstrip("过")

    def _ledger_rec_valid(self, date, rec):
        """台账记录能否用来跳过录入：必须带单号，且单号里的业务日期 == 当前业务日期。
        跨日污染（例如今天批号指向昨天的单号）或读不出日期的记录一律不认。"""
        if not isinstance(rec, dict):
            return False
        dno = str(rec.get("doc_no") or "").strip()
        if not dno:
            return False
        if not date:
            return True
        try:
            import poc_preflight as _pf
            dd = _pf.doc_date_of(dno)
        except Exception:
            dd = ""
        return bool(dd) and dd == date

    def _ledger_drop_invalid(self, date, row, rec):
        """清理跨日污染台账条目（只删该日期+批号+等级+方向的记录），避免下次再被误跳过。"""
        try:
            import poc_ledger
            n = poc_ledger.drop(date, row.get("batch_no"), row.get("grade"), row.get("kind"))
            self._log(f"[跨日保护] 台账记录单号 {rec.get('doc_no', '')} 与业务日期 {date} 不符"
                      f"（批号 {row.get('batch_no', '')}），已忽略并清理 {n} 条")
        except Exception:
            pass

    def _verify_save_doubt_shot(self, image, reason):
        """列表核对存疑/识别失败截图 → 错误包（保留30天，随『导出本次错误』打包）。"""
        try:
            import log_manager as lm
            p = lm.save_failure_image(image, reason=reason, prefix="核对存疑截图",
                                      run_id=getattr(self, "_run_id", None) or None)
            if p:
                try:
                    self._run_fail_shots.append(p)
                except Exception:
                    pass
                self._log(f"[列表OCR] 存疑截图已存入错误包（保留30天）：{p}")
            return p
        except Exception as e:
            self._log(f"[列表OCR] 存疑截图保存失败：{type(e).__name__}: {e}")
            return ""

    def _verify_save_keep_shot(self, image, tag):
        """设置开启『保留核对截图』时保存列表核对截图（7天，随清理缓存删除）。"""
        try:
            import log_manager as lm
            p = lm.save_verify_shot(image, tag=tag, run_id=getattr(self, "_run_id", None) or None)
            return p
        except Exception as e:
            self._log(f"[列表OCR] 保留核对截图保存失败：{type(e).__name__}: {e}")
            return ""

    def _find_list_uia_row_by_batch(self, cl, batch_no, pieces=None, weight=None):
        """仅用于回退时定位列表行（找单号/详情按钮/状态），不单独作为「已录」判定；
        同批号多行时必须按件数+重量精确匹配到对应行。"""
        try:
            r = cl.find_list_row_by_batch(batch_no, pieces=pieces, weight=weight)
            return r
        except Exception:
            return None

    def _fetch_poc_details(self, date="", keep_list="", only_kinds=None):
        """连接 POC 只读遍历采购/调拨已有单据明细，返回明细列表（含 kind 标记）。
        传了 date 就只保留单号日期等于该业务日期的单据，避免把前一天的单据当今天核对；
        only_kinds：只查指定方向（如只查 purchase），避免扫无关的空列表/其它方向浪费前置时间；
        同时（默认开启「读取前自动同步 POC 日期」时）读取前先核对 POC 列表查询日期，
        与业务日期不一致就自动切换并回读校验，切换失败直接停止读取，绝不拿旧日期数据比对。
        整段跑在已初始化 COM 的线程里；任何异常都判「POC 未连通」，由调用方熔断。"""
        import poc_com
        import poc_preflight as pf
        details = []
        ok_read = True
        self.poc_read_error = ""
        self.poc_date_sync_failed = False
        self.poc_list_not_open = False
        want_kinds = None
        if only_kinds:
            try:
                want_kinds = {str(k or "").strip().lower() for k in only_kinds if str(k or "").strip()}
            except Exception:
                want_kinds = None

        def _work():
            from poc_outbound import PocInboundClient, PocTransferClient, ANCHORS
            kind_map = {PocInboundClient: "purchase", PocTransferClient: "transfer"}
            date_sync_enabled = bool(self.cfg.get("auto_sync_poc_date", True))
            sync_logged = False
            # keep_list：录入前刷新比对明细时，把本次要操作的列表排在最后处理，
            # 使该列表在刷新结束后保持“已重新打开 + 已同步业务日期”的干净状态。
            order = [PocInboundClient, PocTransferClient]
            if keep_list == "原料采购入库列表":
                order = [PocTransferClient, PocInboundClient]
            elif keep_list == "原料其它入库列表":
                order = [PocInboundClient, PocTransferClient]
            if want_kinds:
                order = [c for c in order if kind_map[c] in want_kinds]
            by_kind = {"purchase": [], "transfer": []}

            def _scan_kind(cl, kind):
                """列表截图 OCR 主通道 + 只对问题行回退点详情；返回该方向的明细列表。"""
                import poc_list_ocr as lo
                list_name = getattr(cl, "LIST_NAME", "")
                known = []
                try:
                    for x in list(self.rows or []):
                        if x.get("kind") == kind and str(x.get("batch_no") or "").strip():
                            known.append(x.get("batch_no"))
                    for d in list(getattr(self, "poc_details", []) or []) + list(core.load_details_cache(date) or []):
                        if (not d.get("kind") or d.get("kind") == kind) and str(d.get("batch") or "").strip():
                            known.append(d.get("batch"))
                except Exception:
                    pass
                keep_shots = bool(self.cfg.get("keep_verify_screenshots", False))
                scan = cl.scan_list_ocr(expected_batches=known, expected_date=date or "",
                                        expected_warehouse=self._task_warehouse(),
                                        keep_screens=keep_shots,
                                        on_doubt_shot=self._verify_save_doubt_shot,
                                        on_keep_shot=self._verify_save_keep_shot,
                                        run_id=getattr(self, "_run_id", None) or None,
                                        log=self._log,
                                        skip_navigate=bool(date and date_sync_enabled))
                rows_ocr = list(scan.get("rows") or [])
                page = scan.get("page") or {}
                meta = scan.get("meta") or {}
                if meta.get("kept_shots"):
                    self._log(f"[列表OCR] 按『保留核对截图』开关保存了 {len(meta['kept_shots'])} 张核对截图"
                              f"（保留7天，随清理缓存删除）")
                q = meta.get("query") or {}
                if not scan.get("ok") or not q.get("ok", True):
                    why = scan.get("error") or "；".join(q.get("problems") or []) or "查询条件未确认"
                    self._log(f"[列表OCR] {list_name} 主通道不可用（{why}）→ 回退整页详情回读")
                    det = cl.read_existing_details(skip_navigate=True)
                    for d in det:
                        d["via"] = "详情兜底"
                        d["fallback_reason"] = why
                        d["kind"] = kind
                    return det
                report = [x for x in list(self.rows or []) if x.get("kind") == kind]
                fb_reason = {}
                fb_order = []
                unlocatable = False

                def _add_fb(doc, reason):
                    nonlocal unlocatable
                    doc = str(doc or "").strip()
                    if not doc:
                        unlocatable = True
                        return
                    if doc not in fb_reason:
                        fb_reason[doc] = reason
                        fb_order.append(doc)
                    elif reason and reason not in fb_reason[doc]:
                        fb_reason[doc] += "；" + reason

                # ① OCR 自报存疑/遮挡/低置信度的行
                def _valid_doc(d):
                    d = str(d or "").strip()
                    return bool(d) and bool(lo.parse_doc_no(d, 1.0)[3])

                _uia_cache = {"rows": None}

                def _uia_visible_rows():
                    """一次读取当前列表可见行的 UIA 数据，供多条存疑行复用（避免每行都重新遍历 UIA/翻页，省约 4 秒/行）。"""
                    if _uia_cache["rows"] is None:
                        try:
                            _uia_cache["rows"] = cl._list_doc_rows() or []
                        except Exception:
                            _uia_cache["rows"] = []
                    return _uia_cache["rows"]

                def _resolve_doc(r):
                    """OCR 单号/状态非法或存疑时，用 UIA 列表同批号且件数/重量完全一致的行校正；
                    同批号多行（Z13 14件/27件、盛虹 50件/52件）必须按件数+重量选对应行，不能取第一条。"""
                    raw = str(r.get("doc_no") or "").strip()
                    ur = None
                    if r.get("batch"):
                        wb = cl._norm_batch(r.get("batch"))
                        cands = [u for u in _uia_visible_rows()
                                 if cl._norm_batch(u.get("batch")) == wb]
                        exact = [u for u in cands
                                 if lo.qty_equal(r.get("pieces"), r.get("weight"),
                                                 u.get("pieces"), u.get("weight"))]
                        if exact:
                            ur = exact[0]
                        elif len(cands) == 1:
                            ur = cands[0]
                        else:
                            ur = self._find_list_uia_row_by_batch(
                                cl, r.get("batch"), pieces=r.get("pieces"), weight=r.get("weight"))
                    if _valid_doc(raw):
                        return raw, ur
                    if not ur:
                        return "", None
                    udoc = str(ur.get("doc_no") or "").strip()
                    if _valid_doc(udoc) and lo.qty_equal(r.get("pieces"), r.get("weight"),
                                                         ur.get("pieces"), ur.get("weight")):
                        return udoc, ur
                    return "", ur

                for r in rows_ocr:
                    if not r.get("fallback"):
                        continue
                    raw_doc = str(r.get("doc_no") or "").strip()
                    reasons = [str(x) for x in (r.get("fallback_reasons") or [])]
                    dno, ur = _resolve_doc(r)
                    if dno:
                        if dno != raw_doc:
                            r["doc_no"] = dno
                            self._log(f"[列表OCR] 单号 {raw_doc or '空'} 非法/疑似误识别 → 按UIA同批号+件数/重量行校正为 {dno}")
                        # 单号/状态/批号存疑，且 UIA 同行批号+件数+重量+审核状态都能对上：
                        # 截图行已可信，不用点详情（批号被浮窗/贴边遮挡但 OCR 仍读对时，
                        # 以前会为这一行反复点『详情』失败，白耗 1 分多钟）。
                        if (ur is not None
                                and set(reasons) <= {"单号存疑", "状态存疑", "批号存疑/遮挡"}
                                and lo.qty_equal(r.get("pieces"), r.get("weight"),
                                                 ur.get("pieces"), ur.get("weight"))
                                and str(ur.get("status") or "").strip()):
                            ust = str(ur.get("status") or "").strip()
                            if str(r.get("status") or "").strip() != ust:
                                r["status"] = ust
                            r["fallback"] = False
                            r["fallback_reasons"] = []
                            r["uia_doc_fixed"] = True
                            self._log(f"[列表OCR] 单据 {dno} 批号 {r.get('batch')} 件数 {r.get('pieces')}："
                                      f"批号/单号/状态已由UIA同行确认（{ust}），件数/重量一致，无需回退详情")
                            continue
                        _add_fb(dno, "OCR存疑(" + ",".join(reasons) + ")")
                    else:
                        _add_fb("", "OCR存疑(" + ",".join(reasons) + ")")
                # ② 报表行与 OCR 行三要素比对：先做“批号+件数+重量”精确配对，
                # 剩余报表行再看同批号未配对 OCR 行是否数量不符；避免同批号多行（如 Z13 27/14）
                # 因遍历顺序把已精确匹配的 14 件行误判成数量异常去点详情。
                used_idx = set()
                exact_done = set()

                def _ocr_same_batch(x, idx):
                    b = cl._norm_batch(x.get("batch_no"))

                    def _gen():
                        for i, r in enumerate(rows_ocr):
                            if i in used_idx or i == idx or r.get("void"):
                                continue
                            if cl._norm_batch(r.get("batch")) == b:
                                yield i, r
                    return _gen()

                for xi, x in enumerate(report):
                    for i, r in _ocr_same_batch(x, -1):
                        if lo.qty_equal(x.get("pieces"), x.get("weight"), r.get("pieces"), r.get("weight")):
                            used_idx.add(i)
                            exact_done.add(xi)
                            break
                for xi, x in enumerate(report):
                    if xi in exact_done:
                        continue
                    cands = list(_ocr_same_batch(x, -1))
                    if cands:
                        i, r = cands[0]
                        used_idx.add(i)
                        dno = str(r.get("doc_no") or "").strip()
                        if not _valid_doc(dno):
                            d2, _ur = _resolve_doc(r)
                            if d2:
                                dno = d2
                                r["doc_no"] = d2
                        _add_fb(dno, f"数字不一致(OCR {r.get('pieces')}件/{r.get('weight')}kg)")
                    elif not page.get("page_ok"):
                        ur = self._find_list_uia_row_by_batch(cl, x.get("batch_no"),
                                                              pieces=x.get("pieces"), weight=x.get("weight"))
                        if ur and _valid_doc(ur.get("doc_no")):
                            _add_fb(ur.get("doc_no"), "整页校验未通过且OCR未匹配到该批号")
                # ③ 整页校验未通过但逐行未定位出问题行：该页所有 OCR 行回退详情
                if not page.get("page_ok"):
                    if not fb_order and not unlocatable:
                        self._log(f"[列表OCR] {list_name} 整页校验未通过且逐行未定位出问题行 → 回退详情确认")
                        for r in rows_ocr:
                            if not r.get("void"):
                                d_fix, _u = _resolve_doc(r)
                                if d_fix:
                                    r["doc_no"] = d_fix
                                _add_fb(d_fix, "整页校验未通过")
                    if any((not r.get("void")) and (not _resolve_doc(r)[0]) for r in rows_ocr):
                        unlocatable = True
                if unlocatable:
                    self._log(f"[列表OCR] {list_name} 存在无法定位单号的问题行 → 回退整页详情回读")
                    det = cl.read_existing_details(skip_navigate=True)
                    for d in det:
                        d["via"] = "详情兜底"
                        d["fallback_reason"] = "OCR问题行无法定位单号，整表回退"
                        d["kind"] = kind
                    return det
                fb_details = []
                if fb_order:
                    self._log(f"[列表OCR] 仅回退 {len(fb_order)} 行详情：" +
                              "、".join(f"{d}({fb_reason.get(d, '')})" for d in fb_order))
                    try:
                        fb_details = cl.read_existing_details(skip_navigate=True, only_docs=fb_order)
                    except Exception as e:
                        self._log(f"[列表OCR] 回退详情失败：{type(e).__name__}: {e}")
                        fb_details = []
                got_fb = {str(d.get("doc_no") or "").strip() for d in fb_details}

                def _to_detail(r, via):
                    return {
                        "batch": r.get("batch"), "grade": "", "grade_unknown": True,
                        "pieces": r.get("pieces"), "weight": r.get("weight"),
                        "doc_no": str(r.get("doc_no") or "").strip(),
                        "supplier": r.get("supplier") or "", "spec": r.get("spec") or "",
                        "status": r.get("status") or "", "kind": kind,
                        "via": via, "conf": r.get("min_conf"),
                        "field_conf": dict(r.get("conf") or {}),
                        "fallback_reasons": list(r.get("fallback_reasons") or []),
                        "page_check": page.get("page_ok"),
                    }

                det = []
                for d in fb_details:
                    d["kind"] = kind
                    d["via"] = "详情兜底"
                    d["fallback_reason"] = fb_reason.get(str(d.get("doc_no") or "").strip(), "")
                    det.append(d)
                for r in rows_ocr:
                    if r.get("void"):
                        self._log(f"[列表OCR] 忽略非有效单据 {r.get('doc_no')} {r.get('batch')} 状态={r.get('status')}")
                        continue
                    dno = str(r.get("doc_no") or "").strip()
                    if dno in fb_reason and dno in got_fb:
                        continue  # 已用详情兜底结果替换
                    if dno in fb_reason:
                        det.append(_to_detail(r, "截图判定(详情回退失败)"))
                        self._log(f"[列表OCR] 提示：单据 {dno} 详情回退未读到，暂按截图结果 "
                                  f"{lo.row_brief(r)} 参与判定")
                    else:
                        det.append(_to_detail(r, "截图判定"))
                return det

            for cls in order:
                rt = dict(self.cfg["runtime"]); rt["dry_run"] = True
                cl = cls(rt, ANCHORS, full_cfg=self.cfg)
                cl.attach()
                try:
                    cl.page_log = self._log
                except Exception:
                    pass
                list_name = getattr(cl, "LIST_NAME", "")
                if date and date_sync_enabled:
                    if not sync_logged:
                        self._log(f"[日期同步] 读取前核对 POC 列表查询日期（目标业务日期 {date}）…")
                        sync_logged = True
                    # 每个入库列表单独同步日期后立刻读取：同步前会关掉旧入库窗口并重新打开目标页，
                    # 避免多页签并存时日期写到后台/旧页、回读一直不变。
                    ok, msg = pf.sync_read_dates(cl, [list_name], date, self._log)
                    if not ok:
                        if "列表页未打开" in str(msg or ""):
                            raise _ListNotOpenError(msg)
                        raise _DateSyncError(msg)
                elif date and not sync_logged:
                    sync_logged = True
                    # 线程里读普通 dict 配置，避免跨线程访问 Tk 变量
                    self._log("[日期同步] 『读取前自动同步 POC 日期』未勾选，按 POC 当前页面日期读取"
                              f"（目标业务日期 {date}）")
                det = _scan_kind(cl, kind_map[cls])
                by_kind[kind_map[cls]].extend(det)
            # 明细顺序保持「采购入库在前、调拨转入在后」，不因处理顺序改变影响核对
            details.extend(by_kind["purchase"])
            details.extend(by_kind["transfer"])

        try:
            self._poc_io_busy = True
            poc_com.run_with_com(_work, self._log, "比对/回读")
            self._poc_live_connected = True
        except _ListNotOpenError as e:
            ok_read = False
            self._poc_live_connected = False
            self.poc_read_error = str(e)
            self.poc_list_not_open = True
            self.poc_date_sync_failed = False
            self._log(f"[列表未打开] {e}")
        except _DateSyncError as e:
            ok_read = False
            self._poc_live_connected = False
            self.poc_read_error = str(e)
            self.poc_date_sync_failed = True
            self._log(f"[停止读取] {e}")
        except Exception as e:
            ok_read = False
            self._poc_live_connected = False
            self.poc_read_error = poc_com.describe(e)
            self._log(f"连接 POC 失败: {self.poc_read_error}（{type(e).__name__}: {e}）")
        finally:
            self._poc_io_busy = False
        self.poc_read_ok = ok_read
        self.poc_state = "ok" if ok_read else ("unknown" if self.poc_list_not_open else "fail")
        if not ok_read:
            self._poc_live_connected = False
        try:
            self._ui(self._update_status_bar)
        except Exception:
            pass
        if date and ok_read:
            keep, drop = [], 0
            for d in details:
                dd = pf.doc_date_of(d.get("doc_no"))
                if dd and dd != date:
                    drop += 1
                    continue
                keep.append(d)
            if drop:
                self._log(f"[按业务日期过滤] 掉 {drop} 条非 {date} 的历史明细，留 {len(keep)} 条")
            details = keep
        elif date and not ok_read:
            details = []
        return details

    # ---------- POC 连通熔断 ----------
    def _set_stale(self, text, bad=False):
        try:
            self.stale_var.set(text)
            self.stale_lbl.configure(foreground=("#b00000" if bad else "#1f6f3f"))
        except Exception:
            pass

    def _set_poc_fence(self, ok, msg=""):
        """POC 没连通就熔断：禁录入、行标「核对失败」、顶部红色告警。"""
        self.poc_state = "ok" if ok else "fail"
        if not ok:
            self._poc_live_connected = False
        self.poc_fail_msg = "" if ok else (msg or self.poc_read_error or "未知原因")
        try:
            self.run_btn.configure(state="normal" if ok else "disabled")
        except Exception:
            pass
        if ok:
            self._log("[POC 连通] 核对有效，可以开始录入")
            self._update_status_bar()
            return
        for x in getattr(self, "rows", []):
            if x.get("kind") in ("purchase", "transfer"):
                x["record_state"] = "核对失败"
                x.pop("doc_no", None)
        self._set_stale(f"POC连接失败，本次核对无效：{self.poc_fail_msg}", bad=True)
        self._render()
        self._log(f"[熔断] POC 未连通（{self.poc_fail_msg}）：已禁用「开始录入」，"
                  f"入库行状态改为「核对失败」，请点『重连 POC』后重新比对")
        self._update_status_bar()

    def _warn_list_not_open(self, msg):
        """POC 目标列表页未打开：只提示并保留状态，不熔断、不把行标「核对失败」。"""
        err = str(msg or self.poc_read_error or "POC 列表页未打开")
        self._log(f"[列表未打开] {err}（未熔断：保留当前清单与核对结果，未写入任何单据；"
                  "请把 POC 窗口点到最前再点『重连 POC』重试）")
        try:
            self._update_status_bar()
        except Exception:
            pass
        def _show():
            try:
                messagebox.showwarning(
                    "POC 列表页未打开",
                    err + "\n\n未熔断：本次没有写入任何单据，清单与核对结果保持不变。\n"
                    "请确认 POC 窗口没有被其它软件遮挡、没有弹窗挡着，把 POC 窗口点到最前，"
                    "再点『重连 POC』重试。")
            except Exception:
                pass
        self._ui(_show)

    def promote_recorded(self, items, kind):
        """录入成功的行只在界面上回填为「已录」；合计表的 POC 数一律来自 POC 真实单据，
        不把报表行伪装成 POC 明细（否则件差算不准、还会被当缓存带到第二天）。"""
        if items:
            self._apply_record_marks(self.poc_details)

    def _apply_record_marks(self, details):
        """按已有明细回填每行 record_state：已录 / 新增 / 待核对。"""
        if getattr(self, "poc_state", "") == "fail":
            self._log("[跳过标记] POC 未连通，不把任何行标成「新增」")
            return
        try:
            import poc_preflight as _pf
            tdate_local = self._target_date()
        except Exception:
            _pf = None
            tdate_local = ""
        # 跨日保护 ①：内存里的 poc_details 带日期标记，切了业务日期页签后若仍放着前一天的
        # 明细，整批丢弃（哪怕某些明细缺单号，也不能拿来标今天「已录」）。
        pdate = getattr(self, "_poc_details_date", "")
        if (details is getattr(self, "poc_details", None) and tdate_local and pdate
                and pdate != tdate_local):
            self._log(f"[跨日保护] 内存 POC 明细属于 {pdate}，当前业务日期 {tdate_local}；"
                      f"已整批丢弃，不标已录、不写今日台账")
            self.poc_details = []
            details = []
        idx = {}
        dropped_other_day = 0
        dropped_no_doc = 0
        kept_details = []
        for d in (details or []):
            if not isinstance(d, dict):
                continue
            b = str(d.get("batch") or "").strip()
            if not b:
                continue
            # 防跨日污染 ②：POC 明细必须带单号，且单号里的业务日期 == 当前业务日期；
            # 缺单号或非当日的（前一天页签/旧缓存/回读缺字段）一律不认。
            if tdate_local and _pf is not None:
                dno = str(d.get("doc_no") or "").strip()
                dd = _pf.doc_date_of(dno) if dno else ""
                if not dno or not dd:
                    dropped_no_doc += 1
                    continue
                if dd != tdate_local:
                    dropped_other_day += 1
                    continue
            kept_details.append(d)
            idx.setdefault(self._nb(b), []).append(d)
        if dropped_other_day or dropped_no_doc:
            self._log(f"[跨日保护] 忽略 {dropped_other_day + dropped_no_doc} 条无效/历史明细"
                      f"（非 {tdate_local} {dropped_other_day} 条、缺单号 {dropped_no_doc} 条；"
                      f"不写今日台账、不标已录）")
        details = kept_details
        if (dropped_other_day or dropped_no_doc) and getattr(self, "poc_details", None) is not None:
            # 内存里也只保留属于当前业务日期的明细，避免旧明细反复参与核对/写台账
            self.poc_details = kept_details
        import poc_list_ocr as _lo
        # 同批号多行必须逐行核销：每条 POC 明细（单号+批号+件数+重量）只能被一条报表行占用；
        # 品牌/供应商不一致单独成态「品牌/供应商不符」，绝不判新增重开单；OCR 品牌不拿白名单覆盖原文
        _pair_map = _ra.classify_rows(
            [x for x in self.rows if x.get("kind") in ("purchase", "transfer")], details,
            cfg=getattr(self, "cfg", None))
        for x in self.rows:
            if x["kind"] not in ("purchase", "transfer"):
                x["record_state"] = "—"
                continue
            _p = _pair_map.get(id(x), {"state": "new", "detail": None})
            hit = _p.get("detail")
            wp = core.to_number(x.get("pieces"))
            ww = core.to_number(x.get("weight"))
            _rp = "" if wp is None else f"{float(wp):g}"
            _rw = "" if ww is None else f"{float(ww):.2f}"
            if _p.get("state") == "new" or hit is None:
                x["record_state"] = "新增"
                x["doc_no"] = ""
                x.pop("qty_exc", None)
                self._log(f"[核对] 行{x.get('row')} {x.get('batch_no')}：截图判定 置信度— "
                          f"POC 未找到（报表 {_rp}件/{_rw}kg）→ 新增")
                continue
            via = str(hit.get("via") or "详情兜底")
            conf = hit.get("conf")
            conf_s = "—" if conf is None else f"{float(conf):.2f}"
            hp_s = "—" if hit.get("pieces") is None else f"{float(hit.get('pieces')):g}"
            hw_s = "—" if hit.get("weight") is None else f"{float(hit.get('weight')):.2f}"
            if _p.get("state") == "brand_mismatch":
                # 批号查到但品牌/供应商不一致：单独标黄/红状态，禁止判成「新增」重开单
                why = str(_p.get("mismatch") or "品牌/供应商不一致")
                x["record_state"] = "品牌/供应商不符"
                x["doc_no"] = str(hit.get("doc_no") or "")
                x.pop("qty_exc", None)
                x["brand_mismatch"] = {
                    "doc_no": x["doc_no"], "reason": why,
                    "report_brand": x.get("brand"), "report_supplier": x.get("supplier"),
                    "poc_supplier": hit.get("supplier"), "poc_brand": hit.get("brand"),
                    "poc_pieces": hit.get("pieces"), "poc_weight": hit.get("weight"),
                    "via": via, "conf": conf,
                }
                self._log(f"[核对] 行{x.get('row')} {x.get('batch_no')}：{via} 置信度{conf_s} "
                          f"POC 单 {x['doc_no']} 已有同批号明细，但{why}（报表 {_rp}件/{_rw}kg）"
                          f"→ 品牌/供应商不符（不判新增、不重开单，请人工核对）")
                continue
            if _p.get("state") == "recorded":
                rec_state = _ra.record_state_for_status(hit.get("status"))
                x["record_state"] = rec_state
                x["doc_no"] = str(hit.get("doc_no") or "")
                x.pop("qty_exc", None)
                st_txt = str(hit.get("status") or "").strip() or "待审核"
                self._log(f"[核对] 行{x.get('row')} {x.get('batch_no')}：{via} 置信度{conf_s} "
                          f"POC {hp_s}件/{hw_s}kg 状态={st_txt}（报表 {_rp}件/{_rw}kg）→ {rec_state}")
                # 比对确认已录的，顺手写进当日台账，下次开程序不连 POC 也知道这条已入账
                try:
                    import poc_ledger
                    if _pf is None or not tdate_local or _pf.doc_date_of(hit.get("doc_no")) == tdate_local:
                        poc_ledger.put(tdate_local or self._target_date(), x.get("batch_no"), x.get("grade"),
                                       hit.get("doc_no"), x.get("pieces"), x.get("weight"),
                                       x.get("kind"))
                except Exception:
                    pass
            else:
                # 同批号仍有未核销的 POC 明细，但件数/重量对不上：标红「数量异常」，禁止重录
                x["record_state"] = "数量异常"
                x["doc_no"] = str(hit.get("doc_no") or "")
                x["qty_exc"] = {
                    "doc_no": x["doc_no"], "poc_pieces": hit.get("pieces"), "poc_weight": hit.get("weight"),
                    "report_pieces": wp, "report_weight": ww,
                    "via": via, "conf": conf,
                }
                self._log(f"[核对] 行{x.get('row')} {x.get('batch_no')}：{via} 置信度{conf_s} "
                          f"POC {hp_s}件/{hw_s}kg（报表 {_rp}件/{_rw}kg）→ 数量异常（禁止重录，请人工核对差异）")
        # 反向清理：POC 明细里有、报表里已经没有的批号（表格删了但单子还留着）
        stale = []
        for d in details:
            if d.get("kind") not in ("purchase", "transfer"):
                continue
            hit = any(
                self._nb(x["batch_no"]) == self._nb(d.get("batch"))
                and (d.get("grade_unknown") or self._grade_eq_local(d.get("grade"), str(x.get("grade") or "")))
                and (not d.get("kind") or d.get("kind") == x.get("kind"))
                for x in self.rows if x["kind"] in ("purchase", "transfer"))
            if not hit:
                stale.append(d)
        self.stale_details = stale
        self._render()
        n_new = sum(1 for x in self.rows if x.get("record_state") == "新增")
        n_ok_ap = sum(1 for x in self.rows if x.get("record_state") == "已录·审核通过")
        n_ok_pd = sum(1 for x in self.rows if x.get("record_state") == "已录·待审核" or x.get("record_state") == "已录")
        n_exc = sum(1 for x in self.rows if x.get("record_state") == "数量异常")
        n_bm = sum(1 for x in self.rows if x.get("record_state") == "品牌/供应商不符")
        n_warn = sum(1 for x in self.rows if x.get("record_state") == "待核对")
        self._log(f"比对完成：已录·审核通过 {n_ok_ap}、已录·待审核 {n_ok_pd}、新增 {n_new}、"
                  f"品牌/供应商不符 {n_bm}、数量异常 {n_exc}、待核对 {n_warn}（已读取已有明细 {len(details)} 行）")
        if stale:
            self._log("⚠ 发现 POC 已录但报表已删的批号 " + str(len(stale)) + " 条："
                      + "、".join(sorted({str(d.get("batch") or "") for d in stale}))
                      + "（报表已删，单子里还留着，建议清理）")
            self._set_stale("⚠ POC 多余明细 %d 条待清理（报表已删）" % len(stale), bad=True)
            if getattr(self, "auto_clean_var", None) is not None and self.auto_clean_var.get():
                self._ui(lambda: self.start_clean(auto=True))
        else:
            self._set_stale("POC 与报表批号一致，无多余明细", bad=False)

    def start_clean(self, auto: bool = False):
        """反向清理：把「POC 已录、报表已删」的批号从单据里删掉（弃审→删行→保存→审核）。"""
        stale = list(getattr(self, "stale_details", []) or [])
        if not stale:
            if not auto:
                messagebox.showinfo("提示", "没有需要清理的批号（POC 与报表一致）")
            return
        if not auto:
            names = "、".join(sorted({str(d.get("batch") or "") for d in stale}))
            if not messagebox.askyesno(
                    "确认清理",
                    f"将把以下 {len(stale)} 条「报表已删、POC 还留着」的批号从单据里删除：\n\n"
                    f"{names}\n\n流程：打开单据 → 弃审 → 删该行明细 → 保存 → 重新审核。\n确定执行吗？"):
                return
        self.clean_btn.configure(state="disabled")
        self._log(f"开始反向清理 {len(stale)} 条…")

        def work():
            import traceback
            ok, bad = [], []
            try:
                from poc_outbound import PocInboundClient, PocTransferClient, ANCHORS
                cls_map = {"purchase": PocInboundClient, "transfer": PocTransferClient}
                for kind, cls in cls_map.items():
                    todo = [d for d in stale if d.get("kind") == kind]
                    if not todo:
                        continue
                    rt = dict(self.cfg["runtime"])
                    rt["dry_run"] = False
                    rt["save_document"] = True
                    rt["approve_document"] = True
                    cl = cls(rt, ANCHORS, full_cfg=self.cfg)
                    cl.attach()
                    for d in todo:
                        b = str(d.get("batch") or "")
                        self._log(f"  清理 {b}（{d.get('kind')}）…")
                        try:
                            res = cl.remove_batch_from_doc(b, str(d.get("grade") or ""),
                                                           approve_after=True)
                        except Exception as e:
                            res = {"ok": False, "doc_no": "", "msg": f"{type(e).__name__}: {e!r}"}
                            self._log("   " + traceback.format_exc())
                        if res.get("ok"):
                            ok.append(b)
                            self._log(f"   ✔ {b} 已从单据 {res.get('doc_no')} 删除并重新审核")
                        else:
                            bad.append((b, res.get("msg")))
                            self._log(f"   ✘ {b}：{res.get('msg')}")

                # 回读核对：重新读 POC 明细，确认这些批号确实没了
                det = self._fetch_poc_details()
                still = sorted({str(d.get("batch") or "") for d in det
                                if self._nb(d.get("batch")) in {self._nb(b) for b in ok}})
                msg = f"反向清理完成：成功 {len(ok)} 条"
                if bad:
                    msg += f"，失败 {len(bad)} 条"
                if still:
                    msg += "\n回读仍存在：" + "、".join(still) + "（需人工核查）"
                if bad:
                    msg += "\n" + "\n".join(f"  · {b}：{m}" for b, m in bad)
                self._log(msg)
                self.poc_details = det
                self._poc_details_date = self._target_date()
                core.save_details_cache(det, date=self._target_date())
                self._ui(lambda: self._apply_record_marks(det))
                self._ui(lambda: messagebox.showinfo("清理完成", msg))
            except Exception as e:
                self._log(f"反向清理出错: {type(e).__name__}: {e!r}\n{traceback.format_exc()}")
            finally:
                self._ui(lambda: self.clean_btn.configure(state="normal"))

        threading.Thread(target=self._com_thread(work, "反向清理"), daemon=True).start()

    def reconnect_poc(self):
        """重连 POC：本线程重新初始化 COM → 试着 attach → 成功后自动重跑比对。
        明确区分「POC 程序未启动」和「COM 初始化失败」两种原因。"""
        import poc_com
        if not self.rows:
            messagebox.showinfo("提示", "请先读取清单")
            return
        self.recon_btn.configure(state="disabled")
        self._log("开始重连 POC（重新初始化 COM）…")

        def work():
            msg = ""
            try:
                with poc_com.ComSession(self._log, "重连POC") as sess:
                    if sess.error:
                        msg = f"COM 初始化失败：{sess.error}"
                        raise RuntimeError(msg)
                    from poc_outbound import PocClient, ANCHORS
                    rt = dict(self.cfg["runtime"]); rt["dry_run"] = True
                    cl = PocClient(rt, ANCHORS, full_cfg=self.cfg)
                    cl.attach()
                self._log("[重连成功] POC 已连上，开始重新比对…")
                date = self._target_date()
                det = self._fetch_poc_details(date)
                self.poc_details = det
                self._poc_details_date = date
                if not getattr(self, "poc_read_ok", False):
                    if getattr(self, "poc_list_not_open", False):
                        err = self.poc_read_error
                        self._warn_list_not_open(err)
                        return
                    self.root.after(0, lambda: self._set_poc_fence(False))
                    if getattr(self, "poc_date_sync_failed", False):
                        err = self.poc_read_error
                        self._ui(lambda m=err: messagebox.showerror("POC 日期切换失败", m))
                    else:
                        self._ui(lambda: messagebox.showerror(
                            "重连失败", "连上了 POC，但读取已录明细仍失败：\n"
                                        f"{getattr(self, 'poc_read_error', '')}"))
                    return
                self._save_poc_details_cache(det, date)
                self.root.after(0, lambda: self._set_poc_fence(True))
                self.root.after(0, lambda: self._apply_record_marks(det))
            except Exception as e:
                reason = poc_com.describe(e)
                self._log(f"[重连失败] {reason}（{type(e).__name__}: {e}）")
                self.root.after(0, lambda: self._set_poc_fence(False, reason))
                self._ui(lambda: messagebox.showerror("重连失败", reason))
            finally:
                self.root.after(0, lambda: self.recon_btn.configure(state="normal"))

        threading.Thread(target=self._com_thread(work, "重连POC"), daemon=True).start()

    def _save_poc_details_cache(self, details, date):
        """按方向部分刷新时保留另一方向的缓存明细，避免只查采购把调拨缓存清空。"""
        try:
            details = list(details or [])
            have = {str(d.get("kind") or "").strip() for d in details if str(d.get("kind") or "").strip()}
            if have and len(have) < 2:
                old = core.load_details_cache(date) or []
                kept = [d for d in old if str(d.get("kind") or "").strip() not in have]
                core.save_details_cache(kept + details, date=date)
            else:
                core.save_details_cache(details, date=date)
        except Exception:
            pass

    def _compare_kinds_for_rows(self, kinds=None):
        """只查当前清单实际存在的入库方向，避免扫无关的空列表/其它方向浪费前置时间。"""
        try:
            ks = {str(x.get("kind") or "").strip().lower() for x in (self.rows or [])
                  if str(x.get("kind") or "").strip().lower() in ("purchase", "transfer")}
            if kinds:
                allow = {str(k or "").strip().lower() for k in kinds}
                ks &= allow
                if not ks:
                    ks = allow & {"purchase", "transfer"}
            out = sorted(ks)
            return out or None
        except Exception:
            return None

    def annotate_poc_records(self, on_done=None, keep_list="", only_kinds=None):
        """手动入口（『比对 POC 已录』按钮 / 『开始录入』前置比对）：后台连接 POC 读取已有明细并回填标记。
        读取前会按「读取前自动同步 POC 日期」开关把 POC 列表查询日期对齐到业务日期；
        日期切换失败则明确弹窗提示并停止读取（绝不拿旧日期数据比对）。
        on_done：比对成功后在主线程回调（供『开始录入』自动继续）；keep_list：刷完后让该列表保持打开对齐。"""
        if not self.rows:
            messagebox.showinfo("提示", "请先读取清单")
            return
        self.mark_btn.configure(state="disabled")
        self._fresh_compare_done = None
        _okinds = list(only_kinds) if only_kinds else self._compare_kinds_for_rows()
        self._log("开始比对 POC 已有入库单据…" + (f"（仅查方向：{'、'.join(_okinds)}）" if _okinds else ""))

        def work():
            ok = False
            date_box = {"date": ""}
            try:
                date = self._target_date()
                date_box["date"] = date
                self._log(f"比对口径：业务日期 {date}（其余日期的单据不计入）")
                det = self._fetch_poc_details(date, keep_list=keep_list, only_kinds=_okinds)
                self.poc_details = det
                self._poc_details_date = date
                if not getattr(self, "poc_read_ok", False):
                    if getattr(self, "poc_list_not_open", False):
                        err = self.poc_read_error
                        self._warn_list_not_open(err)
                        return
                    self.root.after(0, lambda: self._set_poc_fence(False))
                    if getattr(self, "poc_date_sync_failed", False):
                        err = self.poc_read_error
                        self._ui(lambda m=err: messagebox.showerror("POC 日期切换失败", m))
                    return
                self._save_poc_details_cache(det, date)
                self.root.after(0, lambda: self._set_poc_fence(True))

                def _apply_and_mark():
                    self._apply_record_marks(det)
                    self._fresh_compare_done = {"date": date_box["date"], "ts": time.time(),
                                                "keep_list": keep_list}
                self.root.after(0, _apply_and_mark)
                ok = True
            except Exception as e:
                self._log(f"比对失败: {e}")
                self.root.after(0, lambda: self._set_poc_fence(False, str(e)))
            finally:
                self.root.after(0, lambda: self.mark_btn.configure(state="normal"))
                if ok and on_done is not None:
                    self.root.after(0, on_done)

        threading.Thread(target=work, daemon=True).start()

    def auto_annotate(self):
        """手动读表后的自动比对：只在勾选『自动比对 POC』时调用。

        报表刷新导致清单重建后，行状态一律是「待核对」：**禁止拿本地明细缓存直接标已录/新增**
        （缓存可能落后于 POC，且每行都要重新逐行核销）。只有勾选『启动后自动连接 POC』时
        才发起实时比对；否则保持「待核对」，等用户点『比对 POC 已录』或『开始录入』（会强制实时查重）。
        """
        if not self.auto_mark_var.get() or not self.rows:
            return
        tdate = self._target_date()
        if bool(self.cfg.get("auto_connect_poc", False)):
            self._log(f"[自动比对] 清单已重建（全部待核对）→ 发起实时 POC 比对（{tdate}）…")
            self.annotate_poc_records()
            return
        self._log(f"[自动比对] 清单已重建，全部行保持「待核对」；未勾选『启动后自动连接 POC』，"
                  f"不使用本地明细缓存直接判定（缓存可能过期）。需要核对请点『比对 POC 已录』或直接『开始录入』"
                  f"（开始录入会先强制实时查重）。")

    def _ensure_poc_stock(self):
        """POC 库存为空时，按配置/界面里的导出表路径加载一次，供批号反查厂家。"""
        if self.poc_stock:
            return
        ep = self.poc_export_var.get().strip() or self.cfg.get("poc_export_path", "")
        if ep and os.path.exists(ep):
            try:
                self._load_poc_export(ep, log_prefix="已载入 POC 导出表")
            except Exception as e:
                self._log(f"读取 POC 导出表失败（厂家反查跳过）: {e}")

    @staticmethod
    def _poc_export_signature(path):
        try:
            st = os.stat(path)
            return (os.path.normcase(os.path.abspath(path)), int(st.st_mtime_ns), int(st.st_size))
        except Exception:
            return None

    def _load_poc_export(self, path, log_prefix="已导入 POC 导出表"):
        """按路径重读 POC 导出表并记为 export 基准，同时记住文件签名。"""
        sig = self._poc_export_signature(path)
        stock = core.read_poc_export(path)
        self.poc_stock = stock
        self.poc_stock_valid = True
        self.poc_stock_source = "export"
        self.poc_stock_invalid_reason = ""
        self.cfg["poc_export_path"] = path
        self._poc_export_sig = sig
        self._poc_export_loaded_path = sig[0] if sig else os.path.normcase(os.path.abspath(path))
        self._log(f"{log_prefix}：{os.path.basename(path)}，共 {len(stock)} 个批号（补平基准可信）")
        return stock

    def _refresh_poc_export_if_changed(self, force=False):
        """POC 导出表被重新导出/覆盖或路径变化时自动重读，避免继续拿旧内存数据对账。
        界面回读基准（poc_ui）不在此自动覆盖；返回 True 表示本次重读了文件。"""
        path = self.poc_export_var.get().strip() or self.cfg.get("poc_export_path", "")
        if not path or not os.path.exists(path):
            return False
        if self.poc_stock_source == "poc_ui" and not force:
            return False
        sig = self._poc_export_signature(path)
        if not sig:
            return False
        same = (sig == self._poc_export_sig and sig[0] == self._poc_export_loaded_path)
        if same and self.poc_stock and not force:
            return False
        try:
            self._load_poc_export(path, log_prefix="已自动重读 POC 导出表" if (self.poc_stock or force) else "已导入 POC 导出表")
            if self.rows:
                self._backfill_supplier()
                self._render()
            return True
        except Exception as e:
            self._log(f"读取 POC 导出表失败: {e}")
            return False

    @staticmethod
    def _stop_decision_key(batch, raw):
        import re as _re
        b = _re.sub(r"\s+", "", str(batch or "")).upper()
        r = _re.sub(r"\s+", "", str(raw or ""))
        return f"{b}|{r}"

    def _stop_decision_for(self, batch, raw):
        tbl = self.cfg.get("brand_stop_decisions")
        if not isinstance(tbl, dict):
            return None
        d = tbl.get(self._stop_decision_key(batch, raw))
        return d if isinstance(d, dict) else None

    def _remember_stop_decision(self, batch, raw, action, brand=""):
        tbl = self.cfg.get("brand_stop_decisions")
        if not isinstance(tbl, dict):
            tbl = {}
            self.cfg["brand_stop_decisions"] = tbl
        tbl[self._stop_decision_key(batch, raw)] = {
            "batch_no": str(batch or "").strip(),
            "raw": str(raw or "").strip(),
            "action": str(action or ""),
            "brand": str(brand or "").strip(),
            "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        try:
            self._save_cfg()
        except Exception as e:
            self._log(f"[品牌留痕] 保存停供行处理记忆失败：{type(e).__name__}: {e}")

    def _analyze_brands(self, rows, interactive=False):
        """品牌后处理（读取清单后对全量行调用一次）：
        - 品牌只从 xlsx 单元格直读原文；只做白名单/用户维护别名全字符串精确匹配；
        - 白名单只校验、不静默替换：未命中或与白名单词相似 → 「品牌待确认」标黄并弹窗给候选；
        - 历史推断只按完整批号精确命中出候选，不做光学/规格/字形推断，绝不自动写入；
        - 所有品牌取值变化写留痕日志：原始值、最终值、改动原因（白名单/历史推断/人工选择）。"""
        if not rows:
            return
        self._ensure_poc_stock()
        st = getattr(self, "poc_stock", None) or {}
        # 完整校验白名单 = 配置白名单/供应商映射/词库 + POC 历史入库品牌全集（仅精确校验，不模糊替换）
        wl = set(core.brand_whitelist(self.cfg))
        for v in st.values():
            br = str((v or {}).get("brand") or "").strip()
            if br:
                wl.add(br)
        stop_kws = core.brand_stop_keywords(self.cfg)
        for x in rows:
            raw = str(x.get("brand_raw") or "")
            row_no = x.get("row")
            batch = str(x.get("batch_no") or "")
            old_brand = str(x.get("brand") or "")
            if x.get("brand_unknown"):
                exact, kind = core.resolve_brand_exact(raw, self.cfg, extra_whitelist=wl)
                if exact:
                    x["brand"] = exact
                    x["brand_unknown"] = False
                    x["brand_state"] = None
                    x["brand_inferred"] = False
                    is_red = str(kind).startswith("red_group")
                    x["brand_source"] = "红字组" if is_red else "白名单"
                    x["brand_change_reason"] = (
                        "白名单精确匹配" if kind == "whitelist"
                        else ("红字组配置（用户维护关键词，统一入恒逸稳）"
                              if is_red else "白名单别名映射"))
                    sup, pend = core.supplier_for(self.cfg, exact)
                    if sup:
                        x["supplier"] = sup
                        x["supplier_pending"] = pend
                        x["supplier_src"] = "红字组配置" if is_red else "品牌白名单"
                    self._log(f"[品牌留痕] 行{row_no} 原值「{raw or '空'}」→ 最终「{exact}」 "
                              f"原因={x['brand_change_reason']}（供应商={x.get('supplier') or '待确认'}）")
                    continue
                is_stop = bool(x.get("brand_stop")) or any(k and k in raw for k in stop_kws)
                infer_b, infer_src, hist_cands = (None, "无历史", [])
                if st:
                    infer_b, infer_src, hist_cands = core.infer_brand_from_history(
                        st, batch, str(x.get("spec") or ""), str(x.get("remark") or ""))
                sim_cands = core.brand_similar_candidates(raw, wl) if raw else []
                cands = []
                for c in list(hist_cands) + list(sim_cands):
                    c = str(c or "").strip()
                    if c and c not in cands:
                        cands.append(c)
                x["brand_infer_source"] = infer_src
                x["brand_infer_candidates"] = cands
                if is_stop:
                    dec = self._stop_decision_for(batch, raw)
                    if dec and dec.get("action") == "cancel":
                        x["brand_unknown"] = True
                        x["supplier"] = None
                        x["supplier_pending"] = True
                        x["supplier_src"] = ""
                        x["brand_state"] = "不入库"
                        x["brand_cancelled"] = True
                        x["brand_decision_memory"] = True
                        x["brand_change_reason"] = "沿用上次人工确认：整行取消（停供记忆）"
                        self._log(f"[品牌留痕] 行{row_no} 原值「{raw or '空'}」→ 最终=整行取消（不入库） "
                                  f"原因=沿用上次人工选择（停供记忆，不再弹窗；批号 {batch}）")
                    elif dec and dec.get("action") == "adopt" and str(dec.get("brand") or "").strip():
                        final = str(dec.get("brand") or "").strip()
                        x["brand"] = final
                        x["brand_unknown"] = False
                        x["brand_inferred"] = False
                        x["brand_state"] = None
                        x["brand_decision_memory"] = True
                        x["brand_source"] = "人工确认记忆"
                        x["brand_change_reason"] = "沿用上次人工确认（停供行）"
                        sup, pend = core.supplier_for(self.cfg, final)
                        x["supplier"] = sup
                        x["supplier_pending"] = pend if sup else True
                        x["supplier_src"] = "停供记忆（人工确认品牌）" if sup else ""
                        self._log(f"[品牌留痕] 行{row_no} 原值「{raw or '空'}」→ 最终「{final}」 "
                                  f"原因=沿用上次人工确认（停供记忆，不再弹窗；批号 {batch}；供应商={sup or '待确认'}）")
                    else:
                        x["brand_unknown"] = True
                        x["supplier"] = None
                        x["supplier_pending"] = True
                        x["supplier_src"] = ""
                        x["brand_state"] = "不入库-待确认"
                        x["brand_change_reason"] = "命中停供/取消词"
                        self._log(f"[品牌留痕] 行{row_no} 原值「{raw or '空'}」→ 最终=待确认（不自动改品牌） "
                                  f"原因=命中停供/取消词；候选={cands or '无'}（{infer_src}）")
                else:
                    # 不弹窗、不阻断：白名单未命中一律按 xlsx 原文直接采用，绝不自动归并/改写
                    final_raw = raw.strip()
                    x["brand"] = final_raw
                    x["brand_unknown"] = False
                    x["brand_state"] = None
                    x["brand_inferred"] = False
                    x["brand_infer_brand"] = None
                    x["brand_source"] = "原文直用"
                    x["brand_change_reason"] = "白名单未命中，按原文直接采用（不自动归并）"
                    sup, pend = core.supplier_for(self.cfg, final_raw)
                    x["supplier"] = sup or None
                    x["supplier_pending"] = pend if sup else True
                    x["supplier_src"] = "品牌映射" if sup else "原文直用（POC参照匹配）"
                    extra = f"；候选仅记录不采用={cands}" if cands else ""
                    self._log(f"[品牌留痕] 行{row_no} 原值「{raw or '空'}」→ 最终「{final_raw or '空'}」 "
                              f"原因={x['brand_change_reason']}{extra}")
                continue
            # 非待确认行：清掉遗留品牌待确认状态，并对品牌原文→最终值变化补留痕
            if x.get("brand_state") in (None, "品牌待确认"):
                x["brand_state"] = None
            final = str(x.get("brand") or "")
            if "brand_inferred" not in x:
                x["brand_inferred"] = False
            if raw != final:
                reason_txt = (x.get("brand_change_reason") or x.get("brand_source")
                              or "白名单/别名")
                carry = f"（沿用行{x.get('brand_carried_from')}）" if x.get("brand_carried_from") else ""
                self._log(f"[品牌留痕] 行{row_no} 原值「{raw or '空'}」→ 最终「{final or '空'}」 "
                          f"原因={reason_txt}{carry}")
            elif x.get("brand_source") == "原文直用":
                reason_txt = x.get("brand_change_reason") or "白名单未命中，按原文直接采用（不自动归并）"
                x["brand_change_reason"] = reason_txt
                if raw:
                    self._log(f"[品牌留痕] 行{row_no} 原值「{raw}」→ 最终「{final}」 "
                              f"原因={reason_txt}（不弹窗；供应商={x.get('supplier') or '待POC参照匹配'}）")
            elif x.get("brand_source") == "红字组":
                reason_txt = x.get("brand_change_reason") or "红字组配置（用户维护关键词，统一入恒逸稳）"
                x["brand_change_reason"] = reason_txt
                if raw:
                    self._log(f"[品牌留痕] 行{row_no} 原值「{raw}」→ 最终「{final}」 "
                              f"原因={reason_txt}（归属供应商={x.get('supplier') or '恒逸  稳'}，不弹窗不归并其他品牌）")
            elif x.get("brand_source") == "白名单":
                reason_txt = x.get("brand_change_reason") or "白名单精确匹配"
                if reason_txt not in ("白名单精确匹配", "白名单别名映射"):
                    reason_txt = "白名单精确匹配"
                    x["brand_change_reason"] = reason_txt
                if raw:
                    self._log(f"[品牌留痕] 行{row_no} 原值「{raw}」→ 最终「{final}」 "
                              f"原因={reason_txt}（精确校验未改写原文）")
            if final:
                sup, pend = core.supplier_for(self.cfg, final)
                if sup:
                    x["supplier"] = sup
                    x["supplier_pending"] = pend
                    if not x.get("supplier_src"):
                        x["supplier_src"] = ("红字组配置" if x.get("brand_source") == "红字组" else "品牌映射")
        self._brand_pending = [x for x in rows
                               if x.get("brand_state") in ("品牌待确认", "不入库-待确认")]
        if self._brand_pending and interactive:
            try:
                self.root.after(150, self._prompt_brand_decisions)
            except Exception:
                pass

    def _prompt_brand_decisions(self):
        """主线程逐个弹窗处理品牌待确认/停供待确认行。"""
        pend = [x for x in (getattr(self, "_brand_pending", None) or [])
                if x.get("brand_state") in ("品牌待确认", "不入库-待确认")]
        if not pend:
            return
        self._brand_pending = pend[1:]
        self._brand_decide_one(pend[0])
        try:
            self._render()
        except Exception:
            pass
        self.root.after(80, self._prompt_brand_decisions)

    def _brand_decide_one(self, x):
        row = x.get("row")
        batch = x.get("batch_no")
        spec = x.get("spec")
        raw = str(x.get("brand_raw") or "").strip()
        cands = [str(c) for c in (x.get("brand_infer_candidates") or []) if str(c or "").strip()]
        src = str(x.get("brand_infer_source") or "")
        state = x.get("brand_state")
        if state == "不入库-待确认":
            choices = [("采用「%s」照常入库" % b, b) for b in cands]
            choices += [("整行取消", "cancel"), ("暂不处理", "skip")]
            msg = (f"行 {row}　批号 {batch}\n规格 {spec}\n"
                   f"品牌格原文「{raw}」命中停供/取消词\n"
                   f"候选品牌（仅候选，需人工确认）：{'、'.join(cands) or '无'}\n"
                   f"候选来源：{src or '无'}\n\n"
                   f"该行默认不入库、不自动开单，请选择处理方式：")
            ans = self._brand_choose("停供行处理", msg, choices)
        else:  # 品牌待确认
            choices = [("采用「%s」" % b, b) for b in cands]
            if raw and raw not in cands:
                choices.insert(0, ("按原文「%s」" % raw, raw))
            choices.append(("暂不处理", "skip"))
            msg = (f"行 {row}　批号 {batch}\n规格 {spec}\n"
                   f"品牌格原文「{raw}」\n"
                   f"白名单未命中，候选（仅候选，必须人工确认后写入）：{'、'.join(cands) or '无'}\n"
                   f"候选来源：{src or '无'}\n\n"
                   f"请选择最终品牌（不会自动按相似字形/历史归并）：")
            ans = self._brand_choose("品牌待确认", msg, choices)
        if ans == "skip" or ans is None:
            return
        if ans == "cancel":
            x["brand_state"] = "不入库"
            x["brand_cancelled"] = True
            x["brand_change_reason"] = "人工选择：整行取消"
            self._remember_stop_decision(batch, raw, "cancel", "")
            self._log(f"[品牌留痕] 行{row} 原值「{raw or '空'}」→ 最终=整行取消（不入库） "
                      f"原因=人工选择（批号 {batch}，确认不参与录入；已记住，下次不再询问）")
            return
        # 采用品牌（仅限人工在弹窗中选择的候选或原文）
        final = str(ans or "").strip()
        if final:
            x["brand"] = final
            x["brand_inferred"] = False
            x["brand_unknown"] = False
            x["brand_state"] = None
            x["brand_change_reason"] = "人工选择"
            x["brand_source"] = "人工选择"
            sup, pend = core.supplier_for(self.cfg, final)
            x["supplier"] = sup
            x["supplier_pending"] = pend if sup else True
            x["supplier_src"] = "品牌人工确认" if sup else ""
            self._remember_stop_decision(batch, raw, "adopt", final)
            self._log(f"[品牌留痕] 行{row} 原值「{raw or '空'}」→ 最终「{final}」 "
                      f"原因=人工选择（弹窗确认；候选来源={src or '原文'}；批号 {batch}；已记住，下次不再询问）")

    def _brand_choose(self, title, msg, choices):
        """模态选择对话框：choices=[(label, value), ...]，返回 value；关闭窗口返回 None。"""
        res = {"v": None}
        top = tk.Toplevel(self.root)
        top.title(title)
        top.transient(self.root)
        top.grab_set()
        top.resizable(False, False)
        frm = ttk.Frame(top, padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=msg, wraplength=460, justify="left").pack(anchor="w", pady=(0, 12))
        btns = ttk.Frame(frm)
        btns.pack(anchor="e")

        def pick(v):
            res["v"] = v
            top.destroy()

        for lab, val in choices:
            ttk.Button(btns, text=lab, command=lambda v=val: pick(v)).pack(side="left", padx=4)
        top.protocol("WM_DELETE_WINDOW", lambda: pick(None))
        top.update_idletasks()
        try:
            px = self.root.winfo_rootx()
            py = self.root.winfo_rooty()
            pw = self.root.winfo_width()
            ph = self.root.winfo_height()
            w = top.winfo_reqwidth()
            h = top.winfo_reqheight()
            top.geometry(f"+{px + max(0, (pw - w) // 2)}+{py + max(0, (ph - h) // 3)}")
        except Exception:
            pass
        self.root.wait_window(top)
        return res["v"]

    def _backfill_supplier(self):
        """按 POC 库存【完整批号精确】反查历史品牌，回填当前仍待核实的采购入库行；已识别的不覆盖。
        禁止尾部/包含匹配；POC 历史品牌与本行品牌不一致时不得借用，由查重标「品牌/供应商不符」。"""
        if not self.poc_stock:
            return
        filled = []
        for x in self.rows:
            if x.get("kind") != "purchase" or x.get("supplier"):
                continue
            if x.get("brand_unknown") or x.get("brand_state") in ("品牌待确认", "不入库-待确认"):
                continue
            hist_brand = core.lookup_poc_brand(self.poc_stock, x["batch_no"])
            if not hist_brand:
                continue
            row_brand = str(x.get("brand") or "").strip()
            if row_brand and core.norm_brand_key(hist_brand) != core.norm_brand_key(row_brand):
                self._log(f"[品牌留痕] 行{x.get('row')} 原值「{x.get('brand_raw') or row_brand}」→ 最终「{row_brand}」 "
                          f"原因=批号精确命中历史品牌「{hist_brand}」与本行品牌不一致，拒绝借用/不覆盖")
                continue
            sup, pend = core.supplier_for(self.cfg, hist_brand)
            if not sup:
                # 未写映射表但历史批号精确命中同品牌：沿用品牌名交给 POC 参照做唯一包含匹配（不改品牌）
                sup, pend = hist_brand, True
            old_sup = x.get("supplier") or "空"
            x["supplier"] = sup
            x["supplier_pending"] = pend
            x["supplier_src"] = "POC历史批号精确命中"
            filled.append(f"{x['batch_no']}→{hist_brand}")
            if old_sup != sup:
                self._log(f"[品牌留痕] 行{x.get('row')} 批号 {x['batch_no']} 供应商「{old_sup}」→「{sup}」 "
                          f"原因=历史推断（完整批号精确命中「{hist_brand}」，仅补供应商）")
        if filled:
            self._log(f"按 POC 历史批号精确回填厂家 {len(filled)} 条：{'; '.join(filled)}")

    def _cache_src_mtime(self):
        """记录当前源文件路径、修改时间与大小（取 E 盘本地副本元数据，不额外读盘）。"""
        try:
            meta = core.local_copy_status(self.cfg)
            if meta.get("source_path"):
                self._src_path = os.path.abspath(meta.get("source_path"))
                self._last_mtime = meta.get("source_mtime")
                self._src_size = meta.get("source_size")
                self._src_sig = {
                    "source_path": self._src_path,
                    "source_mtime_ns": meta.get("source_mtime_ns"),
                    "source_size": meta.get("source_size"),
                }
                return
            p = self._src_path
            if not p or not os.path.exists(p):
                p = core.resolve_source_path(self.cfg)
            self._src_path = p
            st = os.stat(p)
            self._last_mtime = st.st_mtime
            self._src_size = st.st_size
            self._src_sig = {
                "source_path": os.path.abspath(p),
                "source_mtime_ns": st.st_mtime_ns,
                "source_size": st.st_size,
            }
        except Exception:
            pass

    def _poc_automation_busy(self):
        """是否正在执行 POC 录入/补平/回读：忙碌期间不让自动刷新换掉当前清单。"""
        return bool(getattr(self, "_adjust_running", False)
                    or getattr(self, "enh_busy", False)
                    or getattr(self, "_poc_io_busy", False)
                    or getattr(self, "_run_watchdog", None) is not None
                    or getattr(self, "_stock_busy", False))

    def _auto_tick(self):
        """定时自动刷新：后台线程只比对源文件修改时间+大小；未变化只从内存缓存过滤刷新
        （不读盘、不解析 Excel）；检测到变化才重新读盘。方向切换或 POC 任务期间暂停。"""
        if getattr(self, "_dir_switching", False) or getattr(self, "_dir_switch_after_id", None) is not None:
            self.root.after(1000, self._auto_tick)
            return
        if self._poc_automation_busy():
            self.root.after(max(10, self.auto_interval) * 1000, self._auto_tick)
            return
        if self.auto_var.get():
            # 后台检测源文件变化（快速签名，不打开/解析工作簿）；完成后回主线程处理
            self._start_source_check_async("auto")
            self._maybe_start_cloud_sync()
        self.root.after(max(10, self.auto_interval) * 1000, self._auto_tick)

    def _maybe_start_cloud_sync(self):
        """按自动刷新间隔在后台检查云端版本；不阻塞界面、不碰 POC。"""
        if getattr(self, "_cloud_sync_busy", False) or self._poc_automation_busy():
            return
        if not bool(self.cfg.get("cloud_auto_sync", True)):
            return
        if not (self.cfg.get("cloud_url") or "").strip():
            return
        now = time.time()
        if now < getattr(self, "_cloud_next_check", 0.0):
            return
        self._cloud_next_check = now + max(10, int(self.auto_interval))
        self._cloud_sync_busy = True

        def _run():
            try:
                self._cloud_check_and_pull(manual=False)
            finally:
                self._cloud_sync_busy = False
        threading.Thread(target=_run, daemon=True).start()

    def _on_cloud_pulled(self, cv, path):
        """后台下载完云端最新副本后，回主线程切到新副本并重读本地清单。
        若正在方向切换（防抖/内存渲染中），延后到切换完成后再应用，避免阻塞切换。"""
        try:
            if getattr(self, "_dir_switching", False) or getattr(self, "_dir_switch_after_id", None) is not None:
                self._log("[自动刷新] 云端最新副本已下载，等当前方向切换完成后再应用")
                self.root.after(300, lambda c=cv, p=path: self._apply_cloud_pull_when_idle(c, p))
                return
            if self._poc_automation_busy():
                return
            self._log(f"[自动刷新] 云端最新报表已下载（fver {cv.get('fver')} / {cv.get('fsize')} 字节），"
                      f"源文件已变化，重新读盘解析…")
            # 云端副本更新属于“检测到源文件变化”触发；强制重读并让 read_list 重新捕获签名
            self._follow_latest_sheet()
            self.read_list(check_cloud=False, trigger="auto", force=True)
            self._update_cloud_badges()
        except Exception as e:
            self._log(f"[自动刷新] 应用云端最新副本失败：{e}")

    def _apply_cloud_pull_when_idle(self, cv, path):
        """方向切换完成后应用后台下载的云端最新副本。"""
        if getattr(self, "_dir_switching", False) or getattr(self, "_dir_switch_after_id", None) is not None:
            try:
                self.root.after(200, lambda: self._apply_cloud_pull_when_idle(cv, path))
            except Exception:
                pass
            return
        self._on_cloud_pulled(cv, path)

    def _on_interval_change(self, *a):
        try:
            self.auto_interval = max(10, int(self.interval_combo.get()))
            self.cfg["auto_refresh_sec"] = self.auto_interval
            self._save_cfg()
        except ValueError:
            pass

    def _on_poc_opt_change(self):
        """POC 三个行为开关变化：立即写回配置持久化（下次启动沿用本机选择）。"""
        try:
            self.cfg["auto_connect_poc"] = bool(self.auto_connect_var.get())
            self.cfg["auto_mark_poc"] = bool(self.auto_mark_var.get())
            self.cfg["auto_sync_poc_date"] = bool(self.auto_sync_date_var.get())
            self.cfg["auto_open_poc_list_on_dir"] = bool(self.auto_open_list_on_dir_var.get())
            self._save_cfg()
            self._log(f"[POC选项] 启动后自动连接 POC={'开' if self.cfg['auto_connect_poc'] else '关'}，"
                      f"切换方向时自动打开 POC 列表={'开' if self.cfg['auto_open_poc_list_on_dir'] else '关'}，"
                      f"自动比对 POC={'开' if self.cfg['auto_mark_poc'] else '关'}，"
                      f"读取前自动同步 POC 日期={'开' if self.cfg['auto_sync_poc_date'] else '关'}")
        except Exception as e:
            self._log(f"保存 POC 选项失败: {e}")

    def _check_cloud_freshness(self):
        """手动读表后的后台云端检查：本地滞后时自动下载云端最新副本并重读，不再只告警。"""
        if getattr(self, "_cloud_sync_busy", False):
            return
        self._cloud_sync_busy = True
        try:
            self._cloud_check_and_pull(manual=True)
        finally:
            self._cloud_sync_busy = False

    def _cloud_check_and_pull(self, manual=False):
        try:
            cfg = dict(self.cfg)
            cv = core.cloud_version(cfg, timeout=6)
            if not cv or not cv.get("fsize"):
                return
            fver, fsize = cv.get("fver"), int(cv["fsize"])
            try:
                cur = core.resolve_source_path(cfg)
                cur_size = os.path.getsize(cur)
            except Exception:
                cur, cur_size = "", 0
            if core.is_cloud_cache_path(cur):
                # 当前读的就是云缓存副本：按 fver/fsize 精确判断，版本没变不重复下载
                if core.cloud_cache_is_current(cv):
                    return
            elif cur_size == fsize:
                # 当前读的是 WPS 本地同步副本且大小已与云端一致：无需下载
                if getattr(self, "_cloud_last_warn_key", ""):
                    self._log(f"[自动刷新] 本地副本已与云端一致（fver {fver} / {fsize} 字节）")
                self._cloud_last_warn_key = ""
                self._cloud_last_ok_key = f"{fver}:{fsize}"
                return
            self._log(f"[自动刷新] 检测到云端报表更新（fver {fver} / {fsize} 字节，"
                      f"本地 {cur_size} 字节），正在下载最新副本…")
            p = core.cloud_download(cfg, fname=cv.get("fname") or "", fver=fver,
                                    expected_size=fsize, timeout=30)
            self._cloud_last_warn_key = ""
            self._cloud_last_ok_key = f"{fver}:{fsize}"
            self._ui(lambda cv=cv, p=p: self._on_cloud_pulled(cv, p))
        except Exception as e:
            key = str(cv.get("fver")) if isinstance(locals().get("cv"), dict) else ""
            if key != getattr(self, "_cloud_last_warn_key", ""):
                self._cloud_last_warn_key = key
                self._log(f"⚠ 云端报表更新但自动下载失败（{type(e).__name__}: {e}）；"
                          "当前仍显示本地旧副本，请点『刷新最新表』重试。")

    def _owner_text(self, x):
        d = self.direction.get()
        kind = x["kind"]
        # 合并/全部方向下要按行给归属：采购看供应商，调拨转入看来源仓
        if kind == "purchase" and d in ("all", "inbound_purchase", "inbound_mixed"):
            sup = (x.get("supplier") or "").strip()
            if sup:
                return sup + ("（待核实）" if x.get("supplier_pending") else "")
            return f"⚠待核实：{x.get('brand') or '未知品牌'}"
        if kind == "transfer" and d in ("all", "inbound_transfer", "inbound_mixed"):
            wh = (x.get("warehouse") or "").strip()
            if wh:
                return wh + ("（待核实）" if x.get("warehouse_pending") else "")
            return "⚠待核实：备注未写转入仓"
        if d == "all":
            return {"领用": "领用出库", "转出": "调拨转出",
                    "purchase": "采购入库", "transfer": "调拨转入"}.get(kind, kind)
        if d == "outbound":
            return "领用出库" + ("（转出）" if kind == "转出" else "")
        if d == "inbound_purchase":
            return x.get("supplier") or "⚠待核实"
        return x.get("warehouse") or "⚠待核实"

    @staticmethod
    def _block_key(kind):
        # 出库块（领用/转出）排前面，入库块（采购/转入）排后面
        return 0 if kind in ("领用", "转出") else 1

    def _display_rows(self):
        return sorted((x for x in self.rows if self._match_search(x)),
                      key=lambda x: (self._block_key(x["kind"]), x["row"]))

    def _insert_block(self, title, rows):
        if not rows:
            return
        n, pcs, wt = core.summarize(rows)
        parent = self.tree.insert(
            "", "end", open=True, tags=("block",),
            text=f"{title}　·　{n} 条")
        for idx, x in enumerate(rows):
            state = x.get("brand_state") or x.get("record_state", "") or ""
            tag = {"新增": "rec_new", "已录": "rec_ok",
                   "已录·审核通过": "rec_ok", "已录·待审核": "rec_ok_pd",
                   "待核对": "rec_warn", "待确认": "rec_pend",
                   "数量异常": "rec_exc", "品牌/供应商不符": "rec_exc",
                   "核对失败": "rec_fail", "录入待确认": "rec_pend",
                   "建档失败": "rec_afail", "失败": "rec_fail", "暂停待录入": "rec_pend",
                   "品牌待确认": "rec_warn", "不入库-待确认": "rec_pend",
                   "不入库": "rec_fail"}.get(state, "")
            ztag = "zebra_odd" if idx % 2 else "zebra_even"
            tags = (tag, ztag) if tag else (ztag,)
            remark_disp = x.get("remark", "")
            if state == "待确认":
                remark_disp = (f"待确认：{x.get('failure_reason') or '回读未通过/需人工核对'}"
                               + ("｜" + remark_disp if remark_disp else ""))
            if state == "已录·待审核":
                _dn = str(x.get("doc_no") or "").strip()
                remark_disp = ("待审核" + (f"｜POC单 {_dn}" if _dn else "")
                               + ("｜" + remark_disp if remark_disp else ""))
            if state == "数量异常":
                q = x.get("qty_exc") if isinstance(x.get("qty_exc"), dict) else {}
                remark_disp = (f"POC单 {q.get('doc_no') or x.get('doc_no') or '—'}："
                               f"POC {q.get('poc_pieces', '—')}件/{q.get('poc_weight', '—')}kg "
                               f"≠ 报表 {q.get('report_pieces', x.get('pieces'))}件/"
                               f"{q.get('report_weight', x.get('weight'))}kg（禁止重录，请核对差异）"
                               + ("｜" + remark_disp if remark_disp else ""))
            if state == "品牌/供应商不符":
                bm = x.get("brand_mismatch") if isinstance(x.get("brand_mismatch"), dict) else {}
                remark_disp = (f"POC单 {bm.get('doc_no') or x.get('doc_no') or '—'}："
                               f"{bm.get('reason') or '品牌/供应商不一致'}"
                               f"（批号已存在，禁止判新增重开单，请人工核对）"
                               + ("｜" + remark_disp if remark_disp else ""))
            if state == "品牌待确认":
                _c = "、".join(x.get("brand_infer_candidates") or []) or "无"
                remark_disp = (f"品牌待确认：原文「{x.get('brand_raw') or '空'}」，候选：{_c}"
                               f"（仅提示，需人工确认；不自动归并）"
                               + ("｜" + remark_disp if remark_disp else ""))
            if state == "建档失败":
                af = x.get("failure_detail") if isinstance(x.get("failure_detail"), dict) else {}
                shot = os.path.basename(str(af.get("screenshot") or x.get("failure_screenshot") or ""))
                remark_disp = (f"建档失败｜步骤：{af.get('step') or '—'}｜实际页面：{af.get('page_title') or '空'}"
                               f"｜实际分类：{af.get('category') or '空'}｜原因：{af.get('reason') or x.get('failure_reason') or ''}"
                               f"｜截图：{shot or '无'}")
            self.tree.insert(parent, "end", tags=tags, values=(
                x["row"], x["brand"], x["spec"], x["grade"], x["batch_no"],
                x["pieces"], x["weight"], state, remark_disp, self._owner_text(x)))

    def _toggle_order(self):
        self.order_var.set("out_first" if self.order_var.get() == "in_first" else "in_first")
        self._sync_order_btn()
        self._render()

    def _sync_order_btn(self):
        self.order_btn.configure(
            text="⇅ 出库在上" if self.order_var.get() == "in_first" else "⇅ 入库在上")

    def _match_search(self, x):
        kw = self.search_var.get().strip().lower()
        if not kw:
            return True
        hay = " ".join([
            str(x.get("brand", "")), str(x.get("spec", "")), str(x.get("grade", "")),
            str(x.get("batch_no", "")), str(x.get("remark", "")), self._owner_text(x),
        ]).lower()
        return kw in hay

    def _render(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        out_rows = sorted((x for x in self.rows
                           if self._block_key(x["kind"]) == 0 and self._match_search(x)),
                          key=lambda x: x["row"])
        in_rows = sorted((x for x in self.rows
                          if self._block_key(x["kind"]) == 1 and self._match_search(x)),
                         key=lambda x: x["row"])
        if self.order_var.get() == "in_first":
            self._insert_block("入库（采购 / 转入）", in_rows)
            self._insert_block("出库（领用 / 转出）", out_rows)
        else:
            self._insert_block("出库（领用 / 转出）", out_rows)
            self._insert_block("入库（采购 / 转入）", in_rows)
        shown = out_rows + in_rows
        n, pcs, wt = core.summarize(shown)
        sheet = self.cfg.get("_resolved_sheet", "")
        hit = self.cfg.get("_sheet_hit", True)
        warn = "" if hit else f"（指定页签未找到，已回退最新页签「{sheet}」）"
        self.stat_var.set(f"{core.DIRECTIONS[self.direction.get()]}：{n} 条 / {pcs:.2f} 件 / {wt}")
        in_rows = [x for x in shown if x["kind"] in ("purchase", "transfer")]
        out_rows = [x for x in shown if x["kind"] in ("领用", "转出")]
        _, ip, iw = core.summarize(in_rows)
        _, op, ow = core.summarize(out_rows)
        self.group_var.set(f"入库 {len(in_rows)} 条 {ip:.2f}件 / {iw}；出库 {len(out_rows)} 条 {op:.2f}件 / {ow}")
        # 指标卡 / 明细计数与日志共用同一份 shown 真实汇总
        try:
            self.metric_count_var.set(str(n))
            self.metric_pieces_var.set(f"{pcs:.2f}")
            self.metric_weight_var.set(f"{wt:,.2f}")
            self.metric_count_sub_var.set(
                f"{core.DIRECTIONS.get(self.direction.get(), '')} · 页签 {sheet or '—'}")
            self.metric_pieces_sub_var.set(
                f"入库 {ip:.2f} 件 · 出库 {op:.2f} 件")
            self.metric_weight_sub_var.set("按报表重量合计")
            self.detail_count_var.set(f"{n} 条记录")
            try:
                self.detail_count_lbl.set_text(f"{n} 条记录", fg=uik.PRIMARY, bg=uik.PRIMARY_SOFT)
            except Exception:
                pass
        except Exception:
            pass
        self._log(f"读取到 {n} 条，合计 {pcs:.2f} 件 / {wt}（页签 {sheet}）{warn}")
        self._render_totals()
        self._update_status_bar()

    def _render_totals(self):
        """报表合计 vs POC 已录合计，按采购/调拨/出库分组核对，差异标红。"""
        for i in self.tot_tree.get_children():
            self.tot_tree.delete(i)

        def _nb(v):
            return re.sub(r"\s+", "", str(v or "")).upper()

        # AA/AAA 定重行报表漏填重量：报表重量记为 0，POC 会自动带出重量；合计重量比对时两边都剔除这些批号，
        # 避免把“报表漏点重量”误报成总重量不符（件数仍全额参与核对）。
        missing_batches = {_nb(x.get("batch_no")) for x in getattr(self, "rows", [])
                           if core.is_fixed_missing_weight(x)}

        def agg(rows):
            pcs = round(sum(x["pieces"] or 0 for x in rows), 2)
            wt = round(sum((x["weight"] or 0) for x in rows if not core.is_fixed_missing_weight(x)), 2)
            return pcs, wt

        poc = {}
        for d in self.poc_details:
            k = d.get("kind")
            a = poc.setdefault(k, [0.0, 0.0])
            a[0] += d["pieces"] or 0
            if _nb(d.get("batch")) not in missing_batches:
                a[1] += d["weight"] or 0

        def poc_agg(kinds):
            p = w = 0.0
            have = False
            for k in kinds:
                if k in poc:
                    have = True
                    p += poc[k][0]; w += poc[k][1]
            return (round(p, 2), round(w, 2)) if have else None

        groups = [
            ("采购入库", ("purchase",)),
            ("调拨入库", ("transfer",)),
            ("总入库", ("purchase", "transfer")),
            ("领用出库", ("领用",)),
            ("调拨出库", ("转出",)),
            ("总出库", ("领用", "转出")),
        ]
        n_ok = n_bad = 0
        for row_idx, (label, kinds) in enumerate(groups):
            rrows = [x for x in self.rows if x["kind"] in kinds]
            rp, rw = agg(rrows)
            pv = poc_agg(kinds)
            if pv is None and getattr(self, "poc_read_ok", False):
                pv = (0.0, 0.0)   # 回读成功但当天该类别确实没有单据：按 0 算，并如实显示件差
            ztag = "zebra_odd" if row_idx % 2 else "zebra_even"
            if pv is None:
                err = getattr(self, "poc_read_error", "") or ""
                text = "回读失败" if err else "未回读"
                n_bad += 1
                self.tot_tree.insert("", "end",
                                     values=(label, rp, "—", "—", rw, "—", "—", text),
                                     tags=("bad", ztag))
                continue
            pp, pw = pv
            dp = round(rp - pp, 2)
            dw = round(rw - pw, 2)
            ok = abs(dp) < 1e-6 and abs(dw) <= max(0.02 * rw, 0.01)
            tag = "ok" if ok else "bad"
            if ok:
                n_ok += 1
            else:
                n_bad += 1
            self.tot_tree.insert("", "end",
                                 values=(label, rp, pp, dp, rw, pw, dw, "一致" if ok else "不符"),
                                 tags=(tag, ztag))
        # 指标卡「差异数」与 POC 合计核对表共用同一结果：非一致（不符/未回读/回读失败）均计数
        try:
            self.tot_ok_pill.set_text(f"一致 {n_ok} 项", uik.SUCCESS, uik.SUCCESS_SOFT)
            self.tot_bad_pill.set_text(f"差异 {n_bad} 项", uik.DANGER, uik.DANGER_SOFT)
            self.metric_diff_var.set(str(n_bad))
            color = uik.SUCCESS if n_bad == 0 else uik.DANGER
            self.metric_diff_sub_var.set(
                "与 POC 合计核对一致" if n_bad == 0 else f"POC 合计核对 {n_bad} 项非一致")
            if getattr(self, "_metric_widgets", None) and len(self._metric_widgets) > 3:
                w = self._metric_widgets[3]
                try:
                    w["value"].configure(fg=color)
                    if w.get("sub") is not None:
                        w["sub"].configure(fg=color)
                    w["dot"].delete("all")
                    w["dot"].create_oval(1, 1, 7, 7, fill=color, outline="")
                except Exception:
                    pass
        except Exception:
            pass


    # ---------- 结存对账 ----------
    def read_balance(self):
        self._sync_cfg(save_path=False)
        try:
            self._log_source()
            self.balance_rows = core.read_balance(self.cfg)
        except Exception as e:
            self._log(f"读结存失败: {e}")
            messagebox.showerror("错误", f"读结存失败:\n{e}")
            return
        # POC 导出表若被重新导出覆盖或尚未加载，读取结存时一并刷新，禁止拿旧内存对账
        self._refresh_poc_export_if_changed()
        self.reconcile()

    def refresh_all(self):
        """按已记住的路径一键重读：库存报表结存 + POC 导出表，再重新比对。"""
        self._sync_cfg(save_path=False)
        # 1) 重读库存报表结存
        try:
            self.balance_rows = core.read_balance(self.cfg)
            self._log(f"已重读库存报表结存：{len(self.balance_rows)} 批号")
        except Exception as e:
            self._log(f"重读库存报表失败: {e}")
            messagebox.showerror("错误", f"重读库存报表失败:\n{e}")
            return
        # 2) 重读 POC 导出表（若已选）
        ep = self.poc_export_var.get().strip()
        if ep and os.path.exists(ep):
            try:
                self.poc_export_var.set(ep)
                self._load_poc_export(ep, log_prefix="已重读 POC 导出表")
                if self.rows:
                    self._backfill_supplier()
                    self._render()
            except Exception as e:
                self._log(f"重读 POC 导出表失败: {e}")
        else:
            self._log("未选 POC 导出表，仅按库存报表结存比对。")
        # 3) 重新比对
        self.reconcile()

    # ---------- POC 库存完整性校验（禁止不完整数据补平） ----------
    def _on_approve_toggle(self):
        """审核是高风险管理动作：勾选必须二次确认，且必须先勾『保存草稿』。"""
        if not self.adj_approve_var.get():
            return
        if not messagebox.askyesno(
                "高风险确认",
                "「审核(高风险)」会让补平单在 POC 直接审核通过，界面无法撤回。\n"
                "建议默认只保存草稿，人工复核无误后再到 POC 审核。\n\n确定要自动审核吗？"):
            self.adj_approve_var.set(False)
            return
        if not self.adj_save_var.get():
            messagebox.showwarning("提示", "审核前必须先保存单据：已同时勾选「保存草稿(待审核)」。")
            self.adj_save_var.set(True)

    def _on_adjust_outbound_mode_toggle(self):
        """调减出库方式：默认其他出库；勾选后改走领用出库，并持久化记住选择。"""
        try:
            v = bool(self.adj_use_outbound_var.get())
            self.cfg["adjust_use_issue_outbound"] = v
            self._save_cfg()
            self._log("[补平设置] 调减出库方式已切换为：" + ("领用出库" if v else "其他出库"))
        except Exception as e:
            self._log(f"[补平设置] 保存出库方式失败: {e}")

    def _adjust_outbound_label(self, with_verb: bool = True) -> str:
        issue = False
        try:
            issue = bool(self.adj_use_outbound_var.get())
        except Exception:
            issue = bool(self.cfg.get("adjust_use_issue_outbound", False))
        if with_verb:
            return "领用出库(调减)" if issue else "其他出库(调减)"
        return "领用出库" if issue else "其他出库"

    def _update_adjust_buttons(self, busy: bool = False):
        """按『POC 库存基准是否可信』刷新『执行补平』按钮和红字提示（不可信一律禁用）。"""
        try:
            if busy or self._adjust_running:
                self.adj_btn.configure(state="disabled", text="补平中…")
                return
            # 不再因“尚未读取/导入导出表”禁用按钮：直接点『执行补平』会自动读导出表并校验
            self.adj_btn.configure(state="normal", text="执行补平")
            if self.poc_stock_valid:
                cur = self.adj_stat.get()
                if cur.startswith(("⛔", "补平中", "正在")):
                    self.adj_stat.set("")
            elif self.poc_stock_invalid_reason:
                self.adj_stat.set("⚠ " + self.poc_stock_invalid_reason)
        except Exception:
            pass

    def _stock_vs_export_check(self, ui_stock: dict):
        """界面回读结果 vs 本机 POC 导出表基准交叉核对；差异过大返回 (False, 原因)（一律禁止补平）。
        注意：本方法会在后台线程调用，只读 self.cfg，不碰 tk 变量。"""
        ep = str(self.cfg.get("poc_export_path", "") or "").strip()
        if not ep or not os.path.exists(ep):
            return True, ""
        try:
            ex = core.read_poc_export(ep)
        except Exception as e:
            self._log(f"[POC读取] 导出表基准暂时读不了（跳过交叉核对）：{e}")
            return True, ""
        if not ex:
            return True, ""
        ui_b, ex_b = set(ui_stock), set(ex)
        missing = sorted(ex_b - ui_b)
        extra = sorted(ui_b - ex_b)
        limit = max(3, int(len(ex_b) * 0.10))
        ui_pcs = sum(float(v.get("pieces") or 0) for v in ui_stock.values())
        ex_pcs = sum(float(v.get("pieces") or 0) for v in ex.values())
        ui_wt = sum(float(v.get("weight") or 0) for v in ui_stock.values())
        ex_wt = sum(float(v.get("weight") or 0) for v in ex.values())
        bad = []
        if len(ui_b) < len(ex_b) * 0.8:
            bad.append(f"界面回读 {len(ui_b)} 个批号，远少于导出表 {len(ex_b)} 个")
        if len(missing) > limit:
            bad.append(f"导出表有而界面缺 {len(missing)} 个批号（如 {', '.join(missing[:5])}），超过容忍上限 {limit}")
        if abs(ui_pcs - ex_pcs) > max(5.0, abs(ex_pcs) * 0.02):
            bad.append(f"件数合计差异过大（界面 {round(ui_pcs, 2)}，导出表 {round(ex_pcs, 2)}）")
        if abs(ui_wt - ex_wt) > max(50.0, abs(ex_wt) * 0.02):
            bad.append(f"重量合计差异过大（界面 {round(ui_wt, 2)}，导出表 {round(ex_wt, 2)}）")
        if bad:
            return False, "；".join(bad)
        if missing or extra:
            self._log(f"[POC读取] 与导出表基准交叉核对通过：缺 {len(missing)} 个、多 {len(extra)} 个，在容忍范围内")
        else:
            self._log(f"[POC读取] 与导出表基准交叉核对通过：{len(ex_b)} 个批号完全一致，件数/重量合计一致")
        return True, ""

    def _on_poc_read_failed(self, msg: str):
        """UI 线程：POC 库存读取失败/不完整 → 禁用补平 + 红字提示 + 引导手动导入导出表。"""
        self.reconcile()
        self._update_adjust_buttons()
        messagebox.showwarning(
            "POC 库存读取不完整",
            f"{msg}\n\n已禁用「执行补平」。\n"
            f"请到 POC『原料库存查询』页点【导出】，再点本工具『导入 POC 导出表』手动导入导出表。")

    def _finish_fetch_stock(self):
        try:
            self.fetch_btn.configure(state="normal", text="从 POC 取库存")
        except Exception:
            pass
        self._update_adjust_buttons()

    def fetch_poc_stock(self):
        """从 POC 原料库存查询完整读取结存：复位筛选→滚动到底→核对底部合计，失败自动重试 3 次。"""
        if not self.balance_rows:
            messagebox.showinfo("提示", "请先读取表格结存")
            return
        if self._stock_busy:
            return
        self._stock_busy = True
        try:
            self.fetch_btn.configure(state="disabled", text="取库存中…")
        except Exception:
            pass
        self.adj_stat.set("正在从 POC 完整读取库存（复位筛选→滚动到底→核对合计）…")
        self._log("从 POC 取库存：复位筛选 → 搜索 → 逐屏滚动到底 → 与列表底部合计核对（最多 3 次）…")

        def job():
            try:
                from poc_outbound import PocClient, ANCHORS
                rt = dict(self.cfg["runtime"])
                rt["dry_run"] = False
                client = PocClient(rt, ANCHORS, full_cfg=self.cfg)
                client.attach()
                stock = client.read_stock(retries=3, log=self._log)
                info = dict(getattr(client, "stock_read_info", {}) or {})
                self._log(f"[POC读取] 完整读全：{info.get('rows')} 行 / {len(stock)} 个批号，"
                          f"合计 {info.get('sum_pieces')} 件 / {info.get('sum_weight')} kg，"
                          f"底部合计 {info.get('footer_pieces')} 件 / {info.get('footer_weight')} kg（一致）")
                # 与导出表基准交叉核对：差异过大一律禁止补平
                ok, why = self._stock_vs_export_check(stock)
                if not ok:
                    self._log(f"[POC读取] 与导出表基准差异过大，禁止补平：{why}")
                    self.poc_stock_invalid_reason = "与导出表差异过大：" + why
                    self.poc_stock_valid = False
                    self.poc_stock_source = ""
                    self._ui(self._on_poc_read_failed, "界面回读与导出表差异过大：" + why)
                    return
                self.poc_stock = stock
                self.poc_stock_source = "poc_ui"
                self.poc_stock_valid = True
                self.poc_stock_invalid_reason = ""
                self._log(f"从 POC 读取到 {len(stock)} 个批号（完整性校验通过）")
                self._ui(self.reconcile)
            except Exception as e:
                why = str(e)
                self._log(f"[POC读取] 失败：{type(e).__name__}: {why}")
                self.poc_stock_valid = False
                self.poc_stock_source = ""
                self.poc_stock_invalid_reason = why
                self._ui(self._on_poc_read_failed, why)
            finally:
                self._stock_busy = False
                self._ui(self._finish_fetch_stock)
        threading.Thread(target=self._com_thread(job, "读取POC库存"), daemon=True).start()

    def _browse_poc_export(self):
        p = filedialog.askopenfilename(
            title="选择 POC 导出的库存表",
            filetypes=[("表格文件", "*.xls *.xlsx *.csv"), ("所有文件", "*.*")])
        if p:
            self.poc_export_var.set(p)
            self._sync_cfg(save_path=False)
            # 选完文件立即读取；不能只改路径让界面继续显示旧内存数据
            self.import_poc_export()

    def import_poc_export(self):
        """导入 POC 库存查询导出的 Excel/CSV 作为 POC 结存来源（比逐行读取快且全）。"""
        path = self.poc_export_var.get().strip()
        if not path:
            path = filedialog.askopenfilename(
                title="选择 POC 导出的库存表",
                filetypes=[("表格文件", "*.xls *.xlsx *.csv"), ("所有文件", "*.*")])
            if not path:
                return
            self.poc_export_var.set(path)
        if not os.path.exists(path):
            messagebox.showerror("错误", f"文件不存在:\n{path}")
            return
        try:
            self._load_poc_export(path)
            if self.rows:
                self._backfill_supplier()
                self._render()
            if not self.balance_rows:
                messagebox.showinfo("提示", "已导入 POC 库存；请先点『读取表格结存』再比对。")
                return
            self.reconcile()
        except Exception as e:
            self._log(f"导入 POC 导出表失败: {e}")
            messagebox.showerror("导入失败", f"无法解析该文件:\n{e}")

    def reconcile(self):
        if not self.balance_rows:
            return
        # 每次比对前检查 POC 导出表是否已被新导出覆盖，变化则自动重读
        self._refresh_poc_export_if_changed()
        self.diff_rows = core.diff_balance(self.balance_rows, self.poc_stock)
        self._render_diff()
        diffs = [d for d in self.diff_rows if d["direction"] != "一致"]
        extra = ""
        if self.poc_stock_source == "poc_ui":
            extra = "（POC 界面完整回读）"
        elif self.poc_stock_source == "export":
            extra = "（POC 导出表）"
        if not self.poc_stock_valid and self.poc_stock_invalid_reason:
            extra += " ⚠基准不可信"
        self.bal_stat.set(f"结存 {len(self.balance_rows)} 行 / POC {len(self.poc_stock)} 批号；差异 {len(diffs)} 条{extra}")
        self._update_adjust_buttons()

    # 差异表列 → 数据字段，及哪些列按数值排序
    _DIFF_FIELD = {
        "batch": "batch_no", "brand": "brand", "spec": "spec", "grade": "grade",
        "t_pcs": "table_pieces", "t_wt": "table_weight", "p_pcs": "poc_pieces",
        "p_wt": "poc_weight", "d_pcs": "diff_pieces", "d_wt": "diff_weight",
        "direction": "direction", "note": "note",
    }
    _DIFF_NUM = {"t_pcs", "t_wt", "p_pcs", "p_wt", "d_pcs", "d_wt"}

    # 定重校验列 → 数据字段
    _FIX_FIELD = {
        "batch": "batch_no", "brand": "brand", "spec": "spec", "grade": "grade",
        "pieces": "pieces", "weight": "weight", "expected": "expected_weight",
        "diff": "weight_diff", "table_unit": "table_unit", "pack": "pack_weight",
        "poc_unit": "poc_unit", "status": "status", "reason": "reason",
    }

    def _sort_by(self, col):
        if self.sort_col == col:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_col = col
            self.sort_reverse = False
        self._render_diff()

    def _sort_key(self, col, d):
        field = self._DIFF_FIELD[col]
        val = d.get(field)
        if col in self._DIFF_NUM:
            try:
                return float(val) if val is not None else 0.0
            except (TypeError, ValueError):
                return 0.0
        return str(val or "")

    def _render_diff(self):
        for i in self.bal_tree.get_children():
            self.bal_tree.delete(i)
        rows = [d for d in self.diff_rows
                if not (self.only_diff.get() and d["direction"] == "一致")
                and self._pass_filters("bal", d)]
        if self.sort_col:
            rows.sort(key=lambda d: self._sort_key(self.sort_col, d),
                      reverse=self.sort_reverse)
        for idx, d in enumerate(rows):
            tag = "ok" if d["direction"] == "一致" else (
                "warn" if d["direction"] == "重量尾差" else "bad")
            ztag = "zebra_odd" if idx % 2 else "zebra_even"
            self.bal_tree.insert("", "end", tags=(tag, ztag), values=(
                d["brand"], d["spec"], d["batch_no"], d["grade"],
                d["table_pieces"], d["table_weight"],
                d["poc_pieces"], d["poc_weight"],
                d["diff_pieces"], d["diff_weight"], d["direction"], d["note"]))
        self._update_balance_metrics()

    def export_diff(self):
        if not self.diff_rows:
            messagebox.showinfo("提示", "请先读取结存并比对")
            return
        path = filedialog.asksaveasfilename(initialdir=HERE, initialfile="结存差异清单.csv",
                                            defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if not path:
            return
        import csv
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["批号", "品牌", "规格", "等级", "表结存件数", "表结存重量",
                         "POC件数", "POC重量", "件差(表-POC)", "重差(表-POC)", "调平建议", "备注"])
            for d in self.diff_rows:
                w.writerow([d["batch_no"], d["brand"], d["spec"], d["grade"],
                            d["table_pieces"], d["table_weight"], d["poc_pieces"], d["poc_weight"],
                            d["diff_pieces"], d["diff_weight"], d["direction"], d["note"]])
        self._log(f"差异清单已导出: {path}")
        messagebox.showinfo("完成", f"差异清单已导出:\n{path}")

    # ---------- 定重校验导出 ----------
    def export_fixed(self):
        rows = getattr(self, "fix_rows", None)
        if not rows:
            messagebox.showinfo("提示", "请先在定重校验页读取并校验")
            return
        path = filedialog.asksaveasfilename(
            initialdir=HERE, initialfile="定重校验清单.csv",
            defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if not path:
            return
        import csv
        sign = self.fix_diff_sign.get()
        diff_head = "重量差(结-应)" if sign == 1 else "重量差(应-结)"
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["批号", "品牌", "规格", "等级", "结存件数", "结存重量",
                         "应有重", diff_head, "重÷件", "表内单包重", "档案单件重", "状态", "说明"])
            for r in rows:
                poc_unit = "" if r["poc_unit"] is None else round(r["poc_unit"], 2)
                pack = r["pack_weight"] if r["pack_weight"] is not None else (r["pack_raw"] or "")
                table_unit = "" if r["table_unit"] is None else round(r["table_unit"], 2)
                expected = "" if r["expected_weight"] is None else round(r["expected_weight"], 2)
                diff = "" if r["weight_diff"] is None else round(r["weight_diff"] * sign, 2)
                w.writerow([r["batch_no"], r["brand"], r["spec"], r["grade"],
                            r["pieces"], r["weight"], expected, diff, table_unit, pack, poc_unit,
                            r["status"], r["reason"]])
        self._log(f"定重校验清单已导出: {path}")
        messagebox.showinfo("完成", f"定重校验清单已导出:\n{path}")

    def export_fix_pack(self):
        """只导出需要改单包重量的批号：当前单包 + 应填档案单件重，方便回表改正。"""
        rows = getattr(self, "fix_rows", None)
        if not rows:
            messagebox.showinfo("提示", "请先在定重校验页读取并校验")
            return
        fix = [r for r in rows if r["status"] in
               ("单包重量错误值", "单包重量不符", "单包重量缺失")]
        if not fix:
            messagebox.showinfo("提示", "没有需要改单包重量的批号。")
            return
        path = filedialog.asksaveasfilename(
            initialdir=HERE, initialfile="待改单包重清单.csv",
            defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if not path:
            return
        import csv
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["批号", "品牌", "规格", "等级", "当前单包重", "应填单包重", "状态", "说明"])
            for r in fix:
                pack = r["pack_weight"] if r["pack_weight"] is not None else (r["pack_raw"] or "")
                suggest = "" if r["poc_unit"] is None else round(r["poc_unit"], 2)
                w.writerow([r["batch_no"], r["brand"], r["spec"], r["grade"],
                            pack, suggest, r["status"], r["reason"]])
        self._log(f"待改单包重清单已导出: {path}（{len(fix)} 条）")
        messagebox.showinfo("完成", f"待改单包重清单已导出 {len(fix)} 条:\n{path}")

    def build_adjust(self):
        """按差额生成补平清单（只出清单 + 可导出 CSV，不连 POC、不建单）。

        与「执行补平」共用同一份计划：件差≠0 → 其他入库(补入)/其他出库(调减)；
        件差=0 只有重量尾差 → 单独的『重量尾差-人工处理清单』，禁止自动建单。
        """
        if not self.diff_rows:
            messagebox.showinfo("提示", "请先读取结存并比对")
            return
        plan = self._build_adjust_plan()
        ins, outs, tail = plan["inbound"], plan["outbound"], plan["weight_tail"]
        ins_pcs = round(sum(x["pieces"] for x in ins), 2)
        outs_pcs = round(sum(x["pieces"] for x in outs), 2)
        off_n = len([x for x in outs if x.get("offbook") or x.get("poc_only")])
        self._log(f"补平清单：其他入库(补入) {len(ins)} 条 / {ins_pcs} 件；"
                  f"其他出库(调减) {len(outs)} 条 / {outs_pcs} 件"
                  + (f"（其中账外批次「表格无此批号」{off_n} 条，全额调减至0）" if off_n else "") + "；"
                  f"重量尾差(只导出不建单) {len(tail)} 条；待人工 {len(plan['manual'])} 条")
        if not ins and not outs and not tail:
            messagebox.showinfo("补平", "没有需要调平的差额。")
            return
        self._adjust_plan = plan
        self._show_adjust_plan(plan, can_execute=False)

    # ---------- 补平：计划 / 预览 / 执行 ----------
    @staticmethod
    def _adjust_need_manual(x: dict, direction: str) -> bool:
        """判断是否跳过、交人工核实（不自动开单）。

        - 无批号：无法定位，跳过。
        - 补入(inbound)：品牌/规格/等级全缺时，参照里定位不到，跳过。
        - 调减(outbound)：按批号在 POC 参照出清；其中「表格无此批号」账外批次
          属于此前漏做出库、POC 里还挂着的批次，按业务规则同样自动全额调减到 0，不再拦。
        """
        if not x.get("batch_no"):
            return True
        if direction == "inbound":
            return not (x.get("brand") or x.get("spec") or x.get("grade"))
        return False

    def _enrich_offbook_item(self, x: dict):
        """『表格无此批号』账外批次：报表里没有品牌/规格/等级/仓库，
        开单前自动从 POC 库存记录（self.poc_stock，已含逐行档案）补全这些字段。"""
        b = str(x.get("batch_no") or "").strip().upper()
        rec = (self.poc_stock or {}).get(b) or {}
        if not rec:
            return x
        for key in ("brand", "spec", "warehouse", "name"):
            if not x.get(key) and rec.get(key):
                x[key] = rec.get(key)
        grade = str(x.get("grade") or "")
        rows = rec.get("rows") or []
        if (not grade or "/" in grade) and len(rows) == 1:
            r0 = rows[0]
            for key in ("brand", "spec", "grade", "warehouse", "name"):
                if (not x.get(key) or key == "grade") and r0.get(key):
                    x[key] = r0.get(key)
        elif not grade and rec.get("grade"):
            x["grade"] = rec.get("grade")
        return x

    def _build_adjust_plan(self) -> dict:
        """把差异行分成四类：补入 / 调减 / 重量尾差(只导出) / 待人工。

        硬规则：件差绝对值 ≤0.01 的行一律不建单（POC 不收 0 件单），只进尾差清单。
        例外：『表格无此批号』账外批次按 POC 结存全额调减为『其他出库(调减)』，
        件数=0 但重量>0 的行（如 E-726080072C）同样按重量全额调减，不进尾差、不跳过；
        开单字段（品牌/规格/等级/仓库）自动从 POC 库存记录带回。
        """
        adj = core.build_adjust_list(self.diff_rows)
        tol = 0.01
        ins, outs, manual, tail, done = [], [], [], [], []
        tail_batch = set()
        try:
            biz_date = self._target_date()
        except Exception:
            biz_date = ""

        for kind, items in (("inbound", adj["inbound"]), ("outbound", adj["outbound"])):
            adj_kind = "in" if kind == "inbound" else "out"
            for x in items:
                pcs = abs(float(x.get("pieces") or 0))
                wt = abs(float(x.get("weight") or 0))
                direction_txt = "其他入库(补入)" if kind == "inbound" else "其他出库(调减)"
                offbook = bool(x.get("offbook") or x.get("poc_only")
                               or x.get("note", "") == "表格无此批号")
                if offbook:
                    self._enrich_offbook_item(x)
                    x["poc_only"] = True
                    x["offbook"] = (kind == "outbound")
                if pcs <= tol:
                    if offbook and kind == "outbound" and wt > 0.02:
                        # 账外批次 POC 件数=0 但仍有重量：按重量全额调减，不归重量尾差
                        x["weight_only"] = True
                    else:
                        if x["batch_no"] not in tail_batch:
                            tail_batch.add(x["batch_no"])
                            tail.append({
                                "batch_no": x["batch_no"], "brand": x.get("brand", ""),
                                "spec": x.get("spec", ""), "grade": x.get("grade", ""),
                                "direction": "其他入库(补入)" if kind == "inbound" else "其他出库(调减)",
                                "pieces": 0.0, "weight": wt,
                                "reason": "件差=0，仅重量尾差，POC 不允许 0 件单",
                            })
                        continue
                if self._adjust_need_manual(x, kind):
                    manual.append({**x, "direction": direction_txt,
                                   "manual_reason": "信息不全，需人工核实"})
                    continue
                # 先查本地补平台账：今天已经建过同样件数（按重量调减的比重量）的单就不再重复提
                prev = adj_ledger_get(biz_date, adj_kind, x["batch_no"], x.get("grade", "")) \
                    if biz_date else None
                if prev:
                    same = abs(float(prev.get("pieces") or 0) - pcs) <= tol
                    if x.get("weight_only"):
                        same = same and abs(float(prev.get("weight") or 0) - wt) <= max(0.05, wt * 1e-4)
                    if same:
                        done.append({**x, "doc_no": prev.get("doc_no", ""),
                                     "direction": "其他入库" if kind == "inbound" else "其他出库"})
                        continue
                (ins if kind == "inbound" else outs).append(x)

        # 日报里直接判成「重量尾差」的行也一并列出（可能不含在上面两个方向里）
        for d in self.diff_rows:
            if d.get("direction") != "重量尾差":
                continue
            b = d["batch_no"]
            if b in tail_batch:
                continue
            tail_batch.add(b)
            tail.append({
                "batch_no": b, "brand": d.get("brand", ""), "spec": d.get("spec", ""),
                "grade": d.get("grade", ""), "direction": "重量尾差",
                "pieces": 0.0, "weight": abs(float(d.get("diff_weight") or 0)),
                "reason": f"件差 {d.get('diff_pieces')}，重差 {d.get('diff_weight')}",
            })
        return {"inbound": ins, "outbound": outs, "manual": manual,
                "weight_tail": tail, "done": done}

    def _write_adjust_csv(self, path: str, plan: dict, tail_only: bool = False):
        import csv
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            if tail_only:
                w.writerow(["批号", "品牌", "规格", "等级", "原方向", "件差", "重差", "说明"])
                for x in plan["weight_tail"]:
                    w.writerow([x["batch_no"], x["brand"], x["spec"], x["grade"],
                                x["direction"], x["pieces"], x["weight"], x["reason"]])
            else:
                w.writerow(["方向", "批号", "品牌", "规格", "等级", "补平件数", "补平重量", "备注"])
                for x in plan["inbound"]:
                    w.writerow(["其他入库(补入)", x["batch_no"], x["brand"], x["spec"],
                                x["grade"], x["pieces"], x["weight"], x["note"]])
                for x in plan["outbound"]:
                    note = x.get("note", "")
                    if x.get("offbook") or x.get("poc_only"):
                        note = ("表格无此批号（账外批次，全额调减至0"
                                + ("，件数0按重量调减" if x.get("weight_only") else "") + "）")
                    w.writerow([self._adjust_outbound_label(), x["batch_no"], x["brand"], x["spec"],
                                x["grade"], x["pieces"], x["weight"], note])
                for x in plan.get("manual", []):
                    w.writerow(["待人工·不建单", x["batch_no"], x.get("brand", ""),
                                x.get("spec", ""), x.get("grade", ""), x.get("pieces", ""),
                                x.get("weight", ""),
                                x.get("manual_reason") or "需人工核对"])
        self._log(f"已导出: {path}")

    def _show_adjust_plan(self, plan: dict, can_execute: bool = True):
        """补平计划预览窗：逐条列出将做什么（件数/重量），确认后才执行。"""
        ins, outs, tail, manual = (plan["inbound"], plan["outbound"],
                                   plan["weight_tail"], plan["manual"])
        done = plan.get("done", [])
        ins_pcs = round(sum(x["pieces"] for x in ins), 2)
        outs_pcs = round(sum(x["pieces"] for x in outs), 2)
        ins_wt = round(sum(float(x.get("weight") or 0) for x in ins), 2)
        outs_wt = round(sum(float(x.get("weight") or 0) for x in outs), 2)

        win = tk.Toplevel(self.root)
        win.title("补平计划（确认后才执行）")
        win.geometry("1080x600")
        win.transient(self.root)

        manual_poc_only = [x for x in manual if str(x.get("manual_reason", "")).startswith("表格无此批号")]
        offbooks = [x for x in outs if x.get("offbook") or x.get("poc_only")]
        offbook_pcs = round(sum(float(x.get("pieces") or 0) for x in offbooks), 2)
        offbook_wt = round(sum(float(x.get("weight") or 0) for x in offbooks), 2)
        _out_label = self._adjust_outbound_label()
        _out_mode = self._adjust_outbound_label(with_verb=False)
        summary = (f"将新增：其他入库(补入) {len(ins)} 张 共 {ins_pcs} 件 / {ins_wt} kg；"
                   f"{_out_label} {len(outs)} 张 共 {outs_pcs} 件 / {outs_wt} kg\n"
                   + (f"其中「表格无此批号」账外批次 {len(offbooks)} 条（{offbook_pcs} 件 / {offbook_wt} kg）："
                      f"按 POC 结存全额调减至 0，品牌/规格/等级/仓库自动从 POC 库存带回\n" if offbooks else "")
                   + f"重量尾差 {len(tail)} 条【只导出，不建单】；待人工 {len(manual)} 条【跳过，不自动开单】"
                   + (f"（其中「表格无此批号」{len(manual_poc_only)} 条，请人工核对）" if manual_poc_only else "")
                   + (f"；本日台账已录 {len(done)} 条【自动跳过】" if done else "")
                   + f"\n调减出库方式：{_out_mode}（结存对账页可勾选切换）"
                   + f"\n当前设置：保存草稿={self.adj_save_var.get()}，"
                     f"自动审核={self.adj_approve_var.get()}"
                     + ("（默认只保存草稿，不自动审核）" if not self.adj_approve_var.get() else "（高风险！）"))
        tk.Label(win, text=summary, justify="left", anchor="w",
                 font=("Microsoft YaHei", 10, "bold"), fg="#0a5").pack(fill="x", padx=10, pady=8)

        # 按钮区先按 bottom 打包，保证窗口再矮也不会被表格挤没
        btns = ttk.Frame(win)
        btns.pack(side="bottom", fill="x", padx=10, pady=8)
        if not can_execute or not self.adj_apply_var.get():
            tk.Label(btns, text="空跑模式：只出计划/可导出 CSV，不会在 POC 建单。",
                     fg="#b00").pack(side="bottom", anchor="w", pady=(4, 0))

        cols = ("direction", "batch", "brand", "spec", "grade", "pieces", "weight", "note")
        tv = ttk.Treeview(win, columns=cols, show="headings", height=16)
        heads = {"direction": "动作", "batch": "批号", "brand": "品牌", "spec": "规格",
                 "grade": "等级", "pieces": "件数", "weight": "重量", "note": "说明"}
        widths = {"direction": 130, "batch": 190, "brand": 100, "spec": 100,
                  "grade": 60, "pieces": 80, "weight": 100, "note": 300}
        for c in cols:
            tv.heading(c, text=heads[c])
            tv.column(c, width=widths[c], anchor="center" if c in ("grade", "pieces", "weight") else "w")
        tv.tag_configure("in", foreground="#0a5")
        tv.tag_configure("out", foreground="#b00")
        tv.tag_configure("tail", foreground="#9a6a00")
        tv.tag_configure("manual", foreground="#b00")
        for x in ins:
            tv.insert("", "end", values=("其他入库(补入)", x["batch_no"], x["brand"], x["spec"],
                                         x["grade"], x["pieces"], x["weight"], x.get("note", "")),
                      tags=("in",))
        for x in outs:
            note = x.get("note", "")
            if x.get("offbook") or x.get("poc_only"):
                note = ("表格无此批号·账外批次全额调减至0"
                        + ("（件数0·按重量调减）" if x.get("weight_only") else ""))
            tv.insert("", "end", values=(_out_label, x["batch_no"], x["brand"], x["spec"],
                                         x["grade"], x["pieces"], x["weight"], note),
                      tags=("out",))
        for x in tail:
            tv.insert("", "end", values=("重量尾差·不建单", x["batch_no"], x["brand"], x["spec"],
                                         x["grade"], "-", x["weight"], x["reason"]), tags=("tail",))
        for x in manual:
            reason = x.get("manual_reason") or "信息不全，需人工核实"
            if reason.startswith("表格无此批号"):
                act = "表格无此批号·待人工"
            else:
                act = "待人工·跳过"
            tv.insert("", "end", values=(act, x["batch_no"], x.get("brand", ""),
                                         x.get("spec", ""), x.get("grade", ""),
                                         x.get("pieces", ""), x.get("weight", ""),
                                         reason + "（不自动开单）"), tags=("manual",))
        for x in done:
            tv.insert("", "end", values=(f"{x['direction']}·已录", x["batch_no"],
                                         x.get("brand", ""), x.get("spec", ""),
                                         x.get("grade", ""), x.get("pieces", ""),
                                         x.get("weight", ""),
                                         f"台账已有单号 {x.get('doc_no', '')}，跳过"),
                      tags=("in",))
        tv.pack(fill="both", expand=True, padx=10)

        def _save(tail_only):
            name = "重量尾差清单.csv" if tail_only else "结存补平清单.csv"
            p = filedialog.asksaveasfilename(initialdir=HERE, initialfile=name,
                                             defaultextension=".csv",
                                             filetypes=[("CSV", "*.csv")])
            if p:
                self._write_adjust_csv(p, plan, tail_only=tail_only)
                messagebox.showinfo("完成", f"已导出:\n{p}", parent=win)

        ttk.Button(btns, text="导出补平清单 CSV",
                   command=lambda: _save(False)).pack(side="left", padx=4)
        ttk.Button(btns, text="导出重量尾差 CSV",
                   command=lambda: _save(True)).pack(side="left", padx=4)
        ttk.Button(btns, text="关闭", command=win.destroy).pack(side="right", padx=4)

        def _execute():
            if not self.poc_stock_valid:
                messagebox.showwarning(
                    "禁止补平",
                    "当前 POC 库存基准不可信，已禁止补平：\n"
                    f"{self.poc_stock_invalid_reason or '请先完整读取/导入 POC 库存'}", parent=win)
                return
            if not self.adj_apply_var.get():
                messagebox.showwarning(
                    "空跑模式",
                    "未勾选「连接 POC 补平」，本次只出计划、不会在 POC 建单。\n"
                    "确实要连 POC 执行请先勾上该复选框。", parent=win)
                return
            if self.adj_approve_var.get() and not self.adj_save_var.get():
                messagebox.showwarning(
                    "安全设置",
                    "已勾选『审核』但未勾选『保存草稿』。\n审核前必须先保存单据：请先勾选『保存草稿(待审核)』，或取消『审核』。",
                    parent=win)
                return
            manual_tip = f"；待人工 {len(manual)} 条不自动开单"
            if manual_poc_only:
                manual_tip += f"（含表格无此批号 {len(manual_poc_only)} 条）"
            if not messagebox.askyesno(
                    "确认执行补平",
                    f"即将连 POC 建单：\n其他入库(补入) {len(ins)} 张 / {ins_pcs} 件\n"
                    f"{_out_label} {len(outs)} 张 / {outs_pcs} 件\n"
                    f"保存草稿={self.adj_save_var.get()}，审核={self.adj_approve_var.get()}"
                    + ("（默认只保存草稿，不自动审核）" if not self.adj_approve_var.get() else "（高风险！）")
                    + f"\n重量尾差 {len(tail)} 条不建单{manual_tip}。\n\n确认执行？", parent=win):
                return
            win.destroy()
            self._do_adjust(plan)

        if can_execute:
            self._exec_btn = ttk.Button(btns, text="确认执行（连 POC 建单）", command=_execute)
            self._exec_btn.pack(side="left", padx=12)
            if not self.adj_apply_var.get():
                self._exec_btn.configure(state="disabled")

    def _auto_load_balance(self):
        """启动时直接读报表结存 + POC 导出表并比对，用户无需先进库存页或手动点读取。"""
        try:
            self._sync_cfg(save_path=False)
            if not self.balance_rows:
                self.balance_rows = core.read_balance(self.cfg)
                self._log(f"启动自动读取表格结存：{len(self.balance_rows)} 行")
            self._refresh_poc_export_if_changed()
            self.reconcile()
        except Exception as e:
            self._log(f"启动自动读取结存失败: {type(e).__name__}: {e}")

    def start_adjust(self):
        """第一段：只生成补平计划（不落单），弹预览窗；确认后才进入第二段执行。"""
        if not self.diff_rows:
            # 直接点『执行补平』时自动补读报表结存与 POC 导出表，无需先手动点读取/比对
            self.read_balance()
        if not self.diff_rows:
            messagebox.showinfo("提示", "未读到结存差异，请确认库存报表和 POC 导出表路径。")
            return
        # 安全闸门：POC 库存基准不可信（读取不完整 / 与导出表差异过大 / 补平后重读失败）一律禁止补平
        if not self.poc_stock_valid:
            why = self.poc_stock_invalid_reason or "请先导入 POC 导出表（直接读取导出文件）"
            self._log(f"[禁止补平] {why}")
            self._update_adjust_buttons()
            messagebox.showwarning(
                "禁止补平",
                f"当前 POC 库存基准不可信，已禁止补平：\n{why}\n\n"
                "请到 POC『原料库存查询』页点【导出】，再回本页选择/导入该导出表即可，无需在界面里翻页取库存。")
            return
        self._log("生成补平计划（不建单）…")
        plan = self._build_adjust_plan()
        ins, outs, tail, manual = (plan["inbound"], plan["outbound"],
                                   plan["weight_tail"], plan["manual"])
        if not ins and not outs and not tail and not manual:
            self._log("补平计划：没有需要调平的差额。")
            messagebox.showinfo("补平", "没有需要调平的差额。")
            return
        ins_pcs = round(sum(x["pieces"] for x in ins), 2)
        outs_pcs = round(sum(x["pieces"] for x in outs), 2)
        off_n = len([x for x in outs if x.get("offbook") or x.get("poc_only")])
        _out_mode_txt = self._adjust_outbound_label(with_verb=False)
        self._log(f"补平计划：补入 {len(ins)} 条/{ins_pcs} 件，调减 {len(outs)} 条/{outs_pcs} 件"
                  + (f"（含账外批次「表格无此批号」{off_n} 条，{_out_mode_txt}全额调减至0）" if off_n else "")
                  + f"，调减出库方式={_out_mode_txt}"
                  + f"，重量尾差 {len(tail)} 条（只导出不建单），待人工 {len(manual)} 条（不自动开单）")
        self._adjust_plan = plan
        self._show_adjust_plan(plan, can_execute=True)

    # ---------- 日志 / 失败截图 / 日志按钮 处理 ----------
    def _log_dir(self) -> str:
        try:
            if self._log_manager is not None:
                return self._log_manager.ensure_log_dir()
        except Exception:
            pass
        d = os.path.join(HERE, "_poc_data", "logs")
        try:
            os.makedirs(d, exist_ok=True)
        except Exception:
            pass
        return d

    def _current_log_path(self) -> str:
        try:
            if self._log_manager is not None:
                return self._log_manager.current_log_path(log_dir=self._log_dir())
        except Exception:
            pass
        return os.path.join(self._log_dir(), f"运行日志_{datetime.now().strftime('%Y%m%d')}.txt")

    def _current_poc_hwnd(self):
        try:
            from poc_outbound import find_window_by_title
            return find_window_by_title("POC", contains=True) or 0
        except Exception:
            return 0

    def _begin_run_tracking(self, tag: str = ""):
        """开始一轮独立运行：生成新的 run_id（成功/失败截图归入同一 run 目录），重置本次日志片段与失败截屏清单。"""
        with self._run_ctx_lock:
            self._run_log_lines = []
            self._run_fail_shots = []
            self._run_tag = tag or ""
            self._float_stage = str(tag or "")
            self._run_started = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        try:
            if self._log_manager is not None:
                self._run_id = self._log_manager.begin_run()
        except Exception:
            pass

    def _failure_shot(self, batch: str, reason: str) -> str:
        """每次失败自动截取 POC 屏幕：文件名含 时间_批号_失败原因，和日志同目录；
        同时把事件写入同目录 adjust_error.log，并登记到本次运行失败截屏清单（供导出 zip）。"""
        d = self._log_dir()
        hwnd = self._current_poc_hwnd()
        path = ""
        try:
            if self._log_manager is not None:
                path = self._log_manager.capture_failure_shot(
                    batch, reason, log_dir=d, poc_hwnd=hwnd, run_id=self._run_id or None)
                self._log_manager.append_error_event(
                    f"[失败] 批号={batch} 原因={reason} 截图={path or '(截屏失败)'}", log_dir=d)
            else:
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                safe_b = re.sub(r'[\\/:*?"<>|\s]+', "_", str(batch or "未知"))[:40]
                safe_r = re.sub(r'[\\/:*?"<>|\s]+', "_", str(reason or ""))[:40]
                path = os.path.join(d, f"失败截图_{stamp}_{safe_b}_{safe_r}.png")
                from PIL import ImageGrab
                ImageGrab.grab().save(path)
        except Exception as e:
            path = ""
            self._log(f"  [失败截屏失败] {type(e).__name__}: {e}")
        if path:
            with self._run_ctx_lock:
                try:
                    if path not in self._run_fail_shots:
                        self._run_fail_shots.append(path)
                except Exception:
                    pass
        return path

    def _adjust_fail_shot(self, batch: str, reason: str) -> str:
        """补平/录入失败留证：统一走 _failure_shot（截图与日志同目录、文件名含时间/批号/原因）。"""
        return self._failure_shot(batch, reason)

    def _on_open_log(self):
        """用系统默认程序打开当前日志，并在资源管理器中定位到该文件。"""
        p = self._current_log_path()
        try:
            if self._log_manager is not None:
                self._log_manager.open_log_file(p, locate=True)
            else:
                os.startfile(p)
        except Exception as e:
            messagebox.showwarning("打开日志失败", f"{p}\n{type(e).__name__}: {e}")
            return
        self._log(f"[日志] 已打开日志并定位：{p}")

    def _on_clear_logs(self):
        """清理日志（二次确认）：先把旧日志按日期归档到 archive\\时间戳，再清空今天的运行日志。"""
        d = self._log_dir()
        arc = getattr(self._log_manager, "ARCHIVE_ROOT", os.path.join(HERE, "_poc_data", "archive")) \
            if self._log_manager is not None else os.path.join(HERE, "_poc_data", "archive")
        if not messagebox.askyesno(
                "清理日志（二次确认）",
                f"确定清理日志吗？\n\n清理前会把旧日志按日期归档到：\n{arc}\\YYYYMMDD_HHMMSS\n"
                "然后清空今天的运行日志（不会删除归档；归档目录可在『清理缓存』单独清理）。"):
            return
        if not messagebox.askyesno("再次确认", "请再次确认：现在执行『归档并清理日志』？"):
            return
        try:
            res = self._log_manager.archive_and_clear(log_dir=d, clear_current=True) if self._log_manager else {}
        except Exception as e:
            messagebox.showerror("清理失败", f"{type(e).__name__}: {e}")
            return
        moved_list = (res or {}).get("moved", []) or []
        moved = len(moved_list) if isinstance(moved_list, (list, tuple)) else int(moved_list or 0)
        arch = (res or {}).get("archive", arc)
        # 重置本次缓冲，不把清理前的日志算进下一次导出
        with self._run_ctx_lock:
            self._run_log_lines = []
        self._log(f"[日志] 清理完成：已归档 {moved} 个日志文件到 {arch}，当前日志已清空")
        self._refresh_cache_usage()
        messagebox.showinfo("清理完成", f"已归档 {moved} 个日志文件到：\n{arch}\n\n当前运行日志已清空。")

    # ---------- 缓存设置 / 占用显示 / 手动清理 / 自动清理 / 容量防护 ----------
    def _cache_settings(self) -> dict:
        def _int(var_name, cfg_key, default):
            try:
                return int(float(str(getattr(self, var_name).get()).strip() or default))
            except Exception:
                return int(self.cfg.get(cfg_key, default) or default)
        try:
            limit = float(str(self.cache_limit_var.get()).strip() or "500")
        except Exception:
            limit = float(self.cfg.get("cache_limit_mb", 500) or 500)
        try:
            archive_first = bool(self.auto_archive_var.get())
            auto_on = bool(self.log_auto_clean_var.get())
        except Exception:
            archive_first = bool(self.cfg.get("auto_archive_before_delete", True))
            auto_on = bool(self.cfg.get("log_auto_clean", True))
        return {
            "log_retention_days": max(1, _int("log_retention_var", "log_retention_days", 30)),
            "shot_retention_days": max(1, _int("shot_retention_var", "shot_retention_days", 7)),
            "fail_shot_retention_days": max(1, _int("fail_shot_retention_var", "fail_shot_retention_days", 30)),
            "keep_recent_runs": max(0, _int("keep_recent_runs_var", "keep_recent_runs", 0)),
            "auto_archive_before_delete": archive_first,
            "cache_limit_mb": limit,
            "auto_on": auto_on,
        }

    def _refresh_cache_usage(self):
        """界面常驻显示缓存目录当前占用；接近上限（≥80%）变黄、超过上限变红。"""
        try:
            if self._log_manager is None:
                return
            ov = self._log_manager.cache_overview(run_id=self._run_id or None)
            limit = float(self._cache_settings().get("cache_limit_mb") or 500)
            cur = float(ov.get("cache_mb", 0))
            try:
                self._cache_mb, self._cache_limit_mb = cur, limit   # 浮窗底部显示缓存占用
            except Exception:
                pass
            # 截图+日志（不含归档）与上限比较
            ratio = cur / limit if limit > 0 else 0
            color = "#c00000" if ratio > 1 else ("#b8860b" if ratio >= 0.8 else "#1f6f3f")
            state = "已超上限!" if ratio > 1 else ("接近上限" if ratio >= 0.8 else "正常")
            self.cache_usage_var.set(
                f"缓存占用：{cur:.2f} MB / 上限 {limit:g} MB（{state}）｜日志 {ov['logs']['files']} 个 {ov['logs']['mb']:.2f}MB · "
                f"截图 {ov['shots']['files']} 个 {ov['shots']['mb']:.2f}MB · 归档 {ov['archive']['files']} 个 {ov['archive']['mb']:.2f}MB")
            if hasattr(self, "cache_status_var"):
                self.cache_status_var.set(
                    f"缓存占用：{cur:.2f} MB / {limit:g} MB（{state}）")
            if hasattr(self, "status_cache_lbl"):
                try:
                    self.status_cache_lbl.configure(fg=color)
                except Exception:
                    pass
            if self.cache_usage_lbl is not None:
                try:
                    self.cache_usage_lbl.configure(foreground=color)
                except Exception:
                    pass
        except Exception:
            pass

    def _cache_tick(self):
        try:
            self._refresh_cache_usage()
            self._maybe_auto_clean()
        except Exception:
            pass
        try:
            self.root.after(30000, self._cache_tick)
        except Exception:
            pass

    def _on_open_cache_dir(self):
        """打开缓存目录（资源管理器定位到截图和日志所在文件夹）。"""
        try:
            if self._log_manager is not None:
                root = self._log_manager.open_cache_dir()
            else:
                root = os.path.join(HERE, "_poc_data")
                os.startfile(root)
            self._log(f"[缓存] 已打开缓存目录：{root}")
        except Exception as e:
            messagebox.showwarning("打开缓存目录失败", f"{type(e).__name__}: {e}")

    def _open_clean_cache_dialog(self):
        """手动「清理缓存」：勾选要清理的对象，显示各目录容量与文件数；二次确认写明
        『将删除 X 个文件、共 Y MB』；只删截图和日志，不动进度文件、任务清单和 POC 配置。"""
        if self._log_manager is None:
            messagebox.showwarning("清理缓存", "日志管理模块未加载。")
            return
        lm = self._log_manager
        try:
            ov = lm.cache_overview(run_id=self._run_id or None)
        except Exception as e:
            messagebox.showerror("清理缓存", f"读取缓存目录失败：{type(e).__name__}: {e}")
            return
        win = tk.Toplevel(self.root)
        win.title("清理缓存")
        win.transient(self.root)
        win.resizable(False, False)
        ttk.Label(win, text="勾选要清理的对象（只删除截图与日志，不会删除进度文件、任务清单和 POC 配置）：",
                  padding=(12, 10, 12, 4)).pack(anchor="w")
        items = [
            ("run_shots", "本次运行的截图", ov["run_shots"]),
            ("logs", "全部日志", ov["logs"]),
            ("shots", "全部截图", ov["shots"]),
            ("archive", "归档目录", ov["archive"]),
        ]
        vars_map = {}
        total_var = tk.StringVar(value="")
        body = ttk.Frame(win, padding=(14, 4, 14, 6))
        body.pack(fill="x")
        for i, (key, label, st) in enumerate(items):
            v = tk.BooleanVar(value=(key == "run_shots"))
            vars_map[key] = v
            ttk.Checkbutton(body, text=f"{label}　（{st['files']} 个文件，{st['mb']:.2f} MB）",
                            variable=v, command=lambda: _upd()).grid(row=i, column=0, sticky="w", pady=3)
        ttk.Label(body, text=f"目录：{self._log_manager.CACHE_ROOT}",
                  foreground="#666").grid(row=4, column=0, sticky="w", pady=(4, 0))
        ttk.Label(win, textvariable=total_var, foreground="#1f6f3f",
                  padding=(14, 4, 14, 4)).pack(anchor="w")

        def _selected_files():
            tg = [k for k, v in vars_map.items() if v.get()]
            try:
                return lm.cache_target_files(tg, run_id=self._run_id or None)
            except Exception:
                return []

        def _upd():
            files = _selected_files()
            mb = sum(f["size"] for f in files) / (1024 * 1024)
            total_var.set(f"已选：将删除 {len(files)} 个文件、共 {mb:.2f} MB")

        def _do_clean():
            tg = [k for k, v in vars_map.items() if v.get()]
            if not tg:
                messagebox.showinfo("清理缓存", "请至少勾选一项。", parent=win)
                return
            files = _selected_files()
            mb = sum(f["size"] for f in files) / (1024 * 1024)
            if not messagebox.askyesno(
                    "确认删除（二次确认）",
                    f"将删除 {len(files)} 个文件、共 {mb:.2f} MB。\n\n"
                    "只删除截图和日志，不影响进度文件、任务清单和 POC 相关配置。\n确认执行吗？", parent=win):
                return
            try:
                res = lm.clean_cache(tg, run_id=self._run_id or None)
            except Exception as e:
                messagebox.showerror("清理失败", f"{type(e).__name__}: {e}", parent=win)
                return
            self._log(f"[清理缓存] 手动清理完成：删除 {res['deleted_files']} 个文件，释放 {res['deleted_mb']:.2f} MB"
                      f"（对象={','.join(tg)}；进度文件/POC配置未动）")
            self._refresh_cache_usage()
            win.destroy()
            messagebox.showinfo("清理完成",
                                f"已删除 {res['deleted_files']} 个文件，释放 {res['deleted_mb']:.2f} MB。")

        btns = ttk.Frame(win, padding=(12, 6, 12, 12))
        btns.pack(fill="x")
        ttk.Button(btns, text="执行清理", command=_do_clean).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="取消", command=win.destroy).pack(side="right")
        _upd()
        try:
            win.grab_set()
        except Exception:
            pass

    def _run_auto_clean(self, reason: str = "定时", show_capacity_tip: bool = True) -> dict:
        """自动清理一次：日志/成功截图/失败截图分别按保留天数、按最近 N 次运行保留、可选先 zip 归档；
        超出容量上限自动清理最旧文件并提示；每次自动清理写一行日志。"""
        if self._log_manager is None:
            return {}
        settings = self._cache_settings()
        try:
            res = self._log_manager.auto_clean(settings=settings)
        except Exception as e:
            self._log(f"[自动清理] 失败：{type(e).__name__}: {e}")
            return {}
        line = (res or {}).get("line", "")
        if line:
            self._log(line + f"（触发={reason}）")
        cap = (res or {}).get("capacity") or {}
        if show_capacity_tip and cap.get("triggered"):
            try:
                msg = (f"缓存目录超过上限（{settings.get('cache_limit_mb')} MB）：\n"
                       f"清理前 {cap.get('before_mb')} MB → 清理后 {cap.get('after_mb')} MB，"
                       f"自动删除最旧文件 {cap.get('deleted_files')} 个。")
                self._log("[容量防护] " + msg.replace("\n", " "))
                self.root.after(0, lambda: messagebox.showinfo("缓存容量提示", msg))
            except Exception:
                pass
        self._refresh_cache_usage()
        return res

    def _maybe_auto_clean(self):
        try:
            if not bool(self.log_auto_clean_var.get()):
                return
            now = time.time()
            if now - float(getattr(self, "_last_auto_clean", 0) or 0) < 3600:
                return
            self._last_auto_clean = now
            self._run_auto_clean(reason="定时", show_capacity_tip=True)
        except Exception:
            pass

    def _startup_log_maintenance(self):
        """启动时自动清理超过保留天数的日志与截图（默认日志30天/成功截图7天/失败截图30天），
        并按磁盘占用上限做容量防护。"""
        try:
            if self._log_manager is None:
                return
            settings = self._cache_settings()
            if settings.get("auto_on", True):
                self._last_auto_clean = time.time()
                self._run_auto_clean(reason="启动", show_capacity_tip=True)
            else:
                res = self._log_manager.enforce_capacity(settings.get("cache_limit_mb", 500))
                cap = res or {}
                if cap.get("triggered"):
                    msg = (f"缓存目录超过上限（{settings.get('cache_limit_mb')} MB）："
                           f"清理前 {cap.get('before_mb')} MB → 清理后 {cap.get('after_mb')} MB，"
                           f"自动删除最旧文件 {cap.get('deleted_files')} 个。")
                    self._log("[容量防护] " + msg)
                    self.root.after(0, lambda: messagebox.showinfo("缓存容量提示", msg))
                self._refresh_cache_usage()
        except Exception as e:
            self._log(f"[日志维护] 自动清理跳过: {e}")

    def _on_export_errors(self):
        """把本次运行日志片段 + 所有失败截屏打包成 zip（文件名带日期时间），完成后打开目录并提示路径。"""
        if self._log_manager is None:
            messagebox.showwarning("导出失败", "日志管理模块未加载。")
            return
        out_dir = (self.error_export_dir_var.get() or "").strip() or os.path.join(HERE, "_poc_data", "error_exports")
        with self._run_ctx_lock:
            lines = list(self._run_log_lines)
            shots = list(self._run_fail_shots)
        note = f"运行标记：{getattr(self, '_run_tag', '') or '—'}\n开始时间：{getattr(self, '_run_started', '—')}"
        try:
            zpath = self._log_manager.export_error_zip(out_dir, lines, shots, extra_note=note,
                                                      log_dir=self._log_dir())
        except Exception as e:
            messagebox.showerror("导出失败", f"{type(e).__name__}: {e}")
            return
        zpath = os.path.abspath(zpath)
        self._log(f"[日志] 本次错误已导出：{zpath}（日志片段 {len(lines)} 行，失败截屏 {len(shots)} 张）")
        # 导出后直接打开所在文件夹并选中 zip（不再弹阻塞弹窗盖住资源管理器）
        opened = False
        try:
            import subprocess
            subprocess.Popen(["explorer", "/select,", os.path.normpath(zpath)])
            opened = True
        except Exception:
            try:
                os.startfile(os.path.dirname(zpath))
                opened = True
            except Exception:
                try:
                    os.startfile(out_dir)
                    opened = True
                except Exception:
                    opened = False
        if opened:
            self._toast("本次错误已导出，已自动打开所在文件夹", "success")
        else:
            self._log("[日志] 导出完成，但未能自动打开文件夹，请手动打开：" + os.path.dirname(zpath))
            messagebox.showinfo("导出完成",
                                f"本次运行日志片段 + 失败截屏已打包：\n{zpath}\n\n"
                                f"未能自动打开输出目录：{out_dir}")

    def _adjust_mark_done(self, kind: str, item: dict):
        """把条目从『失败待重跑』清单移除（已成功保存 / 已按台账或未审核单跳过的都移出）。"""
        lst = self._adjust_fail_plan.get(kind, [])
        try:
            lst.remove(item)
            return
        except ValueError:
            pass
        for i, x in enumerate(lst):
            if (str(x.get("batch_no")) == str(item.get("batch_no"))
                    and str(x.get("grade", "")) == str(item.get("grade", ""))):
                lst.pop(i)
                return

    def _watchdog_settings(self) -> dict:
        try:
            cfg = getattr(self, "cfg", None) or {}
            if self._resume_mod is not None and hasattr(self._resume_mod, "watchdog_config"):
                return self._resume_mod.watchdog_config(cfg)
        except Exception:
            pass
        return {"msg_timeout_ms": 5000, "busy_wait_sec": 45.0, "probe_interval_sec": 2.0,
                "confirm_count": 3, "recover_retries": 2, "auto_dismiss_popup": True}

    def _on_watchdog_status(self, text: str):
        """看门狗线程回调：忙碌等待期间在状态栏显示『POC 忙碌中，已等待 X 秒』；恢复后还原进度文本。"""
        text = str(text or "")
        def _apply():
            self._watchdog_busy_text = text
            try:
                if text:
                    self.poc_health_var.set(f"⏳ {text}")
                else:
                    self.poc_health_var.set(self._last_run_progress_text or "")
            except Exception:
                pass
        self._ui(_apply)

    def _on_watchdog_recover(self, hwnd, attempt: int = 1):
        """看门狗判定真异常前请求的恢复尝试：重新激活 POC 主窗（只用 win32，不跨线程碰 UIA）。"""
        try:
            import win32gui
            import win32con
            h = int(hwnd or 0)
            if h and win32gui.IsWindow(h):
                if win32gui.IsIconic(h):
                    win32gui.ShowWindow(h, win32con.SW_RESTORE)
                try:
                    win32gui.ShowWindow(h, win32con.SW_SHOW)
                except Exception:
                    pass
                try:
                    win32gui.BringWindowToTop(h)
                except Exception:
                    pass
                try:
                    win32gui.SetForegroundWindow(h)
                except Exception:
                    pass
        except Exception:
            pass

    def _attach_watchdog(self, client, timeout_sec: float = 180.0, preview: bool = False):
        """按助手设置创建并挂上看门狗：分级探测 + 忙碌自动恢复 + 弹窗自动处理。
        预演模式放宽阈值（超时×2、忙碌等待×2.5、消息超时×1.5），正式模式保持原严格配置。"""
        if self._resume_mod is None:
            return None
        wc = dict(self._watchdog_settings())
        if preview:
            wc["msg_timeout_ms"] = int(round(wc["msg_timeout_ms"] * 1.5))
            wc["busy_wait_sec"] = round(float(wc["busy_wait_sec"]) * 2.5, 1)
            wc["probe_interval_sec"] = round(max(0.2, float(wc["probe_interval_sec"]) * 1.5), 1)
            timeout_sec = float(timeout_sec) * 2.0
            self._log(f"[POC看门狗·预演放宽] 消息超时={wc['msg_timeout_ms']}ms 忙碌等待上限={wc['busy_wait_sec']:g}s "
                      f"探测间隔={wc['probe_interval_sec']:g}s 总超时={timeout_sec:g}s（正式模式仍用原严格阈值）")
        def _wd_hwnd():
            """看门狗线程取 POC 主窗句柄：只用主线程缓存下来的整数，禁止跨线程读 UIA（模态弹窗时会误报句柄失效）。"""
            h = int(getattr(client, "main_hwnd", 0) or 0)
            try:
                import win32gui
                if h and win32gui.IsWindow(h):
                    return h
                title = (self.cfg.get("poc_window_title") or "POC")
                nh = int(win32gui.FindWindow(None, title) or 0)
                if nh:
                    client.main_hwnd = nh
                    return nh
            except Exception:
                pass
            return h

        wd = self._resume_mod.RunWatchdog(
            _wd_hwnd,
            timeout_sec=timeout_sec, log=self._log,
            msg_timeout_ms=wc["msg_timeout_ms"], busy_wait_sec=wc["busy_wait_sec"],
            probe_interval_sec=wc["probe_interval_sec"], confirm_count=wc["confirm_count"],
            recover_retries=wc["recover_retries"], auto_dismiss_popup=wc["auto_dismiss_popup"],
            status_cb=self._on_watchdog_status, recover_cb=self._on_watchdog_recover).start()
        wd.touch()
        client.on_heartbeat = wd.touch
        client.pause_check = wd.check
        client.health_check = client.pause_check
        client._watchdog = wd
        # 运行控制：client 挂检查点，看门狗挂冻结计时（暂停/急停期间不累计无进展）
        if getattr(self, "run_control", None) is not None:
            client.run_control = self.run_control
            self.run_control.bind_watchdog(wd)
            # 自适应调速器的盲等/轮询也走检查点：等待期间按 Esc / 浮窗急停 1 秒内生效
            try:
                if getattr(client, "tuner", None) is not None:
                    client.tuner.interrupt_cb = self.run_control.checkpoint
            except Exception:
                pass
        self._run_watchdog = wd
        self._log(f"[POC看门狗] 已启动：消息超时={wc['msg_timeout_ms']}ms 忙碌等待上限={wc['busy_wait_sec']:g}s "
                  f"探测间隔={wc['probe_interval_sec']:g}s 连续探测={wc['confirm_count']}次 "
                  f"恢复重试={wc['recover_retries']}次 自动处理弹窗={'开' if wc['auto_dismiss_popup'] else '关'}")
        return wd

    def _start_client_watchdog(self, client, timeout_sec: float = 180.0):
        """给 PocClient 挂 POC 看门狗（分级探测 + 忙碌自动恢复）；预演模式自动放宽阈值。"""
        try:
            pv = bool(getattr(client, "preview_mode", False) or self.cfg.get("preview_mode", False))
            return self._attach_watchdog(client, timeout_sec, preview=pv)
        except Exception as e:
            self._log(f"[看门狗] 启动失败（继续执行）: {e}")
            return None

    def _set_progress_status(self, text: str):
        """更新常驻状态栏（忙碌等待期间不覆盖忙碌提示，恢复后再还原）。"""
        self._last_run_progress_text = str(text or "")
        if getattr(self, "_watchdog_busy_text", ""):
            return
        try:
            self._ui(lambda t=str(text): self.poc_health_var.set(t))
        except Exception:
            pass

    def _refresh_progress_status(self, tp, prefix: str = "进度") -> str:
        if tp is None or not getattr(tp, "data", None):
            return ""
        try:
            cur = (tp.data or {}).get("current") or {}
            text = f"{prefix}：{tp.progress_line()}"
            if cur.get("step"):
                text += f"；当前步骤：{cur['step']}"
        except Exception:
            text = ""
        self._set_progress_status(text)
        return text

    def _pause_shot(self, batch: str, reason: str) -> str:
        """真异常暂停时截取 POC 全屏（含可能的弹窗）到失败截图目录，并登记到本次失败截屏清单。"""
        d = self._log_dir()
        path = ""
        try:
            lm = getattr(self, "_log_manager", None)
            if lm is not None:
                path = lm.capture_failure_shot(batch, reason, log_dir=d, poc_hwnd=0,
                                               prefix="暂停全屏", run_id=getattr(self, "_run_id", "") or None)
                lm.append_error_event(f"[暂停] 批号={batch} 原因={reason} 全屏截图={path or '(截屏失败)'}", log_dir=d)
            else:
                from PIL import ImageGrab
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                safe_b = re.sub(r'[\\/:*?"<>|\s]+', "_", str(batch or "未知"))[:40]
                safe_r = re.sub(r'[\\/:*?"<>|\s]+', "_", str(reason or ""))[:40]
                path = os.path.join(d, f"暂停全屏_{stamp}_{safe_b}_{safe_r}.png")
                ImageGrab.grab().save(path)
        except Exception as e:
            path = ""
            try:
                self._log(f"  [暂停全屏截图失败] {type(e).__name__}: {e}")
            except Exception:
                pass
        if path:
            try:
                with self._run_ctx_lock:
                    if path not in self._run_fail_shots:
                        self._run_fail_shots.append(path)
            except Exception:
                pass
        return path

    def _pause_report(self, tp, err, flow_label: str, fallback_rows: int = 0, wd=None) -> dict:
        """真异常暂停统一报告：全屏截图 + 进度/下一步/当前步骤/弹窗文字（日志与弹窗口径一致）。"""
        reason = str(getattr(err, "reason", err) or "")
        wd = wd if wd is not None else getattr(self, "_run_watchdog", None)
        popup = dict(getattr(wd, "last_popup", None) or {}) if wd is not None else {}
        pop_text = str(popup.get("text") or popup.get("title") or "")
        if tp is not None:
            try:
                sm = tp.summary()
                cur = (tp.data or {}).get("current") or {}
            except Exception:
                sm, cur = {}, {}
        else:
            sm, cur = {}, {}
        total = int(sm.get("total", fallback_rows) or fallback_rows or 0)
        done = int(sm.get("done", 0) or 0)
        entered = int(sm.get("entered", 0) or 0)
        processed = int(sm.get("processed", done + entered) or 0)
        failed = int(sm.get("failed", 0) or 0)
        next_batch = str(sm.get("next_batch") or "")
        step = str(cur.get("step") or "")
        batch = str(cur.get("batch_no") or next_batch or "批量")
        try:
            if tp is not None:
                tp.mark_paused(reason)
        except Exception:
            pass
        shot = self._pause_shot(batch, f"POC异常暂停：{reason}")
        brief = (f"已完成 {processed} 条 / 共 {total} 条（已保存单据 {done} 条，已录入待保存 {entered} 条，"
                 f"失败 {failed} 条）；下一条批号：{next_batch or '—'}")
        log_line = (f"[{flow_label}已暂停] {reason}；{brief}；当前步骤：{step or '—'}；"
                    f"弹窗文字：{pop_text or '无'}；暂停全屏截图：{shot or '(截屏失败)'}；断点已保存，重启后可续跑。")
        msg = (f"检测到 POC 真异常，已暂停（不再硬点）：\n{reason}\n\n"
               f"弹窗文字：{pop_text or '无'}\n"
               f"进度：{brief}\n"
               f"当前步骤：{step or '—'}\n"
               f"暂停全屏截图：{shot or '(截屏失败)'}\n\n"
               "断点进度已保存，重启助手可续跑。")
        try:
            self._log(log_line)
        except Exception:
            pass
        try:
            self._last_run_progress_text = f"⏸ {flow_label}已暂停：{brief}；当前步骤：{step or '—'}"
            self._watchdog_busy_text = ""
            self._ui(lambda t=self._last_run_progress_text: self.poc_health_var.set(t))
        except Exception:
            pass
        return {"log": log_line, "msg": msg, "brief": brief, "shot": shot,
                "next_batch": next_batch, "processed": processed, "total": total,
                "done": done, "entered": entered, "failed": failed, "step": step,
                "popup_text": pop_text}

    def _stop_client_watchdog(self, wd=None):
        try:
            if wd is None:
                wd = getattr(self, "_run_watchdog", None)
            if wd is not None:
                wd.stop()
            self._run_watchdog = None
        except Exception:
            pass

    # ---------- 运行控制（全局热键 / 可恢复暂停 / 急停 / 单步） ----------
    def _hotkey_labels(self):
        """当前生效的三个键位（界面显示用，Esc 简写）。"""
        kp = str(self.hk_pause_var.get() or "F9").strip() or "F9"
        ks = str(self.hk_step_var.get() or "F10").strip() or "F10"
        ke = str(self.hk_stop_var.get() or "Escape").strip() or "Escape"
        if ke.lower() == "escape":
            ke = "Esc"
        return kp, ks, ke

    def _refresh_hotkey_hint(self):
        """刷新页面顶部运行控制条的键位提示文字。"""
        try:
            kp, ks, ke = self._hotkey_labels()
            if getattr(self, "rc_hint_lbl", None) is not None:
                self.rc_hint_lbl.configure(
                    text=f"键位：{kp} 暂停/继续 · {ks} 单步 · 连按两次 {ke} 急停"
                         "（运行中任意窗口生效，可改）")
        except Exception:
            pass

    def _set_rc_buttons(self, running=False, state=""):
        """运行控制按钮可用状态：仅任务运行期间可点；暂停时暂停键变『继续』。"""
        try:
            kp, ks, ke = self._hotkey_labels()
            active = bool(running)
            st = "normal" if active else "disabled"
            for b in (getattr(self, "rc_pause_btn", None), getattr(self, "rc_step_btn", None),
                      getattr(self, "rc_stop_btn", None)):
                if b is not None:
                    b.configure(state=st)
            if getattr(self, "rc_step_btn", None) is not None:
                self.rc_step_btn.configure(text=f"⏭ 单步 ({ks})")
            if getattr(self, "rc_stop_btn", None) is not None:
                self.rc_stop_btn.configure(text=f"■ 急停 ({ke})")
            if getattr(self, "rc_pause_btn", None) is not None:
                paused = state in ("paused", "pause_pending")
                self.rc_pause_btn.configure(text=(f"▶ 继续 ({kp})" if paused else f"⏸ 暂停 ({kp})"))
        except Exception:
            pass

    def _rc_click(self, name):
        """页面按钮触发运行控制（与全局热键走同一入口，带 0.5 秒防误触）。"""
        rc = getattr(self, "run_control", None)
        if rc is None:
            return
        try:
            if not rc.is_active():
                return
            rc.trigger(name, via="button")
        except Exception as e:
            self._log(f"[运行控制] 按钮 {name} 触发失败：{e}")

    def _on_runcontrol_state(self, state, reason, snap):
        """运行控制状态变化回调（主线程）：更新窗口标题、状态栏与运行控制按钮（日志由 RunControl 写）。"""
        base = "POC 出入库助手"
        next_act = str((snap or {}).get("next_action") or "")
        kp, ks, ke = self._hotkey_labels()
        try:
            self._set_rc_buttons(running=state in ("running", "pause_pending", "paused", "step", "stop_pending",
                                                   "after_current_pending"), state=state)
        except Exception:
            pass
        try:
            if state == "paused":
                self.root.title(f"⏸ 已{reason} — {base}")
            elif state == "stop_pending":
                self.root.title(f"⏹ 急停中… — {base}")
            elif state == "step":
                self.root.title(f"⏭ 单步 — {base}")
            elif state == "after_current_pending":
                self.root.title(f"⏹ 本单录完后停止 — {base}")
            elif state == "after_current_done":
                self.root.title(f"⏹ 本单已录完，停止 — {base}")
            elif state == "running":
                self.root.title(f"▶ 运行中 — {base}")
            else:
                self.root.title(base)
        except Exception:
            pass
        try:
            if state == "paused":
                txt = f"⏸ 已{reason}；下一步：{next_act or '—'}（{kp} 继续 / {ke} 急停）"
            elif state == "stop_pending":
                txt = "⏹ 急停请求中…（断点已保留）"
            elif state == "step":
                txt = f"⏭ 单步；下一步：{next_act or '—'}"
            elif state == "after_current_pending":
                txt = "⏹ 已请求『本单录完后停止』：当前单据录完保存后停止（不打断本单）"
            elif state == "after_current_done":
                txt = "⏹ 本单已录完，按要求停止后续开单（断点已保留）"
            elif state == "running":
                txt = self._last_run_progress_text or "▶ 运行中"
            else:
                txt = ""
            self.poc_health_var.set(txt)
        except Exception:
            pass

    def _begin_run_session(self):
        self._float_run_started = time.time()
        self._float_starting = False
        if getattr(self, "run_control", None) is not None:
            self.run_control.begin_session()

    def _end_run_session(self):
        if getattr(self, "run_control", None) is not None:
            self.run_control.end_session()
        self._run_flags = None
        self._float_run_started = 0.0
        self._float_stage = ""
        try:
            self.root.title("POC 出入库助手")
        except Exception:
            pass

    def _effective_run_flags(self):
        """本次任务的录入模式/保存/审核快照：由 start_run 落定，执行线程只读快照不回头读界面勾选。
        浮窗『开始录入』继承主界面当前全部选项（预演/保存/审核/只录前N/连接POC），与主界面按钮同一份参数；
        执行线程只读本快照。没有快照（补录/调整等旁路）才退回读界面变量。"""
        rf = getattr(self, "_run_flags", None)
        if isinstance(rf, dict):
            pv = bool(rf.get("pv", False))
            return pv, bool(rf.get("save", False) and not pv), bool(rf.get("approve", False) and not pv)
        pv = bool(getattr(self, "preview_var", None) and self.preview_var.get())
        save = False if pv else bool(getattr(self, "save_var", None) and self.save_var.get())
        approve = False if pv else bool(getattr(self, "approve_var", None) and self.approve_var.get()
                                          and getattr(self, "save_var", None) and self.save_var.get())
        return pv, save, approve

    def _wrap_run_session(self, fn):
        def runner(*a, **kw):
            self._begin_run_session()
            try:
                return fn(*a, **kw)
            finally:
                self._end_run_session()
        return runner

    def _handle_stop(self, e, runner, client, flow):
        """急停收尾：关闭未保存窗体（不半途保存）→ 落盘断点 → 截图留证 → 还原界面。"""
        self._log(f"[急停] {e.reason}；开始收尾（关闭未保存窗体 + 落盘断点 + 截图）…")
        closed = False
        if runner is not None:
            try:
                runner._close_discard()
                closed = True
            except Exception as ex:
                self._log(f"[急停] 关闭未保存窗体失败（runner）：{ex}")
        if not closed and client is not None:
            try:
                if getattr(client, "doc_hwnd", None):
                    if hasattr(client, "discard_doc"):
                        client.discard_doc()
                    else:
                        client._close_win(client.doc_hwnd)
                    client.doc_hwnd = None
                    closed = True
            except Exception as ex:
                self._log(f"[急停] 关闭未保存窗体失败（client）：{ex}")
        shot = self._pause_shot(
            getattr(runner, "_current_batch", "") or "急停", f"急停收尾：{e.reason}")
        tp = getattr(self, "_run_progress", None)
        if tp is not None:
            try:
                tp.mark_paused(f"用户急停：{e.reason}")
            except Exception:
                pass
        self._last_run_progress_text = f"⏹ 已急停：{e.reason}；断点已保存，重启助手可续跑"
        self._watchdog_busy_text = ""
        self._ui(lambda t=self._last_run_progress_text: self.poc_health_var.set(t))
        msg = (f"已急停并收尾：\n{e.reason}\n\n"
               f"已关闭未保存窗体；断点进度已保存（已完成条目、当前条目、POC 会话状态）。\n"
               f"重启助手后可从断点继续。")
        if not closed:
            msg += "\n\n⚠ 未保存窗体未能自动关闭，请人工检查 POC 并关闭该窗体。"
        self._ui(lambda m=msg: messagebox.showwarning("已急停", m))
        self._log(f"[急停] 收尾完成：关闭未保存窗体={'是' if closed else '否'}，截图={shot or '(无)'}")

    def _task_warehouse(self) -> str:
        """任务进度/续跑确认用的目标仓库（优先出库默认仓，其次入库配置仓库）。"""
        fo = self.cfg.get("fixed_outbound") or {}
        return str(fo.get("warehouse") or self.cfg.get("inbound_warehouse")
                   or (self.cfg.get("runtime") or {}).get("warehouse") or "华茂原料仓库-玻璃厂")

    def _do_adjust(self, plan: dict, reuse_progress: bool = False):
        """第二段：按钮置灰 + 进度反馈，后台线程里连 POC 建单（线程内做 COM 初始化）。
        reuse_progress=True：断点续跑/重跑失败条目（沿用已有 TaskProgress，不重建任务清单）。"""
        if not reuse_progress and not self.poc_stock_valid:
            messagebox.showwarning("禁止补平",
                                   f"当前 POC 库存基准不可信，已禁止补平：\n{self.poc_stock_invalid_reason or ''}")
            self._update_adjust_buttons()
            return
        if self.adj_approve_var.get() and not self.adj_save_var.get():
            messagebox.showwarning("安全设置", "已勾选『审核』但未勾选『保存草稿』：审核前必须先保存单据。")
            return
        self._adjust_running = True
        self._begin_run_tracking("执行补平")
        # 在 UI 线程拍下本次执行的开关快照，后台线程不再读 tk 变量
        self._adjust_run_save = bool(self.adj_save_var.get())
        self._adjust_run_approve = bool(self.adj_approve_var.get() and self._adjust_run_save)
        self._adjust_run_issue_outbound = bool(self.adj_use_outbound_var.get())
        self._log("[补平方式] 调减出库走：" + ("领用出库" if self._adjust_run_issue_outbound else "其他出库（默认）"))
        try:
            self._adjust_run_date = self._target_date()
        except Exception:
            self._adjust_run_date = ""
        # 断点续跑：点执行补平时先把每条拆成独立任务（批号/动作/件数/重量/仓库/日期）原子写入本地进度文件
        if not reuse_progress or getattr(self, "_run_progress", None) is None or not getattr(self._run_progress, "data", None):
            try:
                if self._resume_mod is not None:
                    tp = self._resume_mod.TaskProgress()
                    wh = self._task_warehouse()
                    date = self._adjust_run_date
                    raw_refs, tmp_rows = [], []
                    for kind, act in (("inbound", "补入"), ("outbound", "调减")):
                        for it in plan.get(kind, []) or []:
                            r = dict(it)
                            r["_task_kind"] = kind
                            raw_refs.append(it)
                            tmp_rows.append(r)
                    tp.create_run(
                        "adjust", "执行补平", tmp_rows,
                        action="补平", warehouse=wh, date=date,
                        extra={"inbound_n": len(plan.get("inbound", []) or []),
                               "outbound_n": len(plan.get("outbound", []) or []),
                               "out_mode": "领用出库" if self._adjust_run_issue_outbound else "其他出库",
                               "save": self._adjust_run_save, "approve": self._adjust_run_approve},
                        action_fn=lambda r: ("补入" if r.get("_task_kind") == "inbound" else "调减", wh, date))
                    for task, orig in zip(tp.data["tasks"], raw_refs):
                        orig["_task_id"] = task["id"]
                        task["item"]["_task_id"] = task["id"]
                        task["item"]["_task_kind"] = task["kind"]
                    self._run_progress = tp
                    sm = tp.summary()
                    self._log(f"[断点续跑] 已把本次补平拆成 {sm['total']} 条独立任务写入进度文件："
                              f"{tp.path}（初始状态=待执行）")
            except Exception as e:
                self._log(f"[断点续跑] 写入进度文件失败（不影响本次执行）: {type(e).__name__}: {e}")
                self._run_progress = None
        # 补平前的库存基准快照：补平后回读 POC 用来核对「已调减的批号确实扣掉/归零」
        try:
            import copy
            self._adjust_base_stock = copy.deepcopy(self.poc_stock or {})
        except Exception:
            self._adjust_base_stock = {}
        self._prefetched_after_stock = None
        self._prefetched_after_problems = []
        self._applied_local_stock = None
        self._post_local_problems = []
        self._last_applied_items = []
        self._offbook_done_items = []
        self._update_adjust_buttons(busy=True)
        self.adj_stat.set("补平中… 正在连接 POC")
        # 待重跑清单 = 本次计划全部条目；成功一条移出一条，任何中断/单条失败都会精确留在里面
        self._adjust_fail_plan = {
            "inbound": list(plan.get("inbound", [])),
            "outbound": list(plan.get("outbound", [])),
        }
        try:
            self.retry_btn.configure(state="disabled")
        except Exception:
            pass
        threading.Thread(target=self._com_thread(self._run_adjust, "补平"),
                         args=(plan,), daemon=True).start()

    def _run_adjust(self, plan: dict):
        import traceback, datetime
        ins, outs = plan["inbound"], plan["outbound"]
        tp = getattr(self, "_run_progress", None)   # TaskProgress（断点续跑：每条完成/失败立即原子落盘）
        done, failed, checks, skipped = [], [], [], []
        applied = []          # 本次保存成功的条目 [(kind, item)]，补平后回读核对预期结存用
        offbook_done = []     # 本次成功出掉的『表格无此批号』账外批次
        doc_nos = []
        no = ""
        ledger_ok = []
        client = None
        total = len(ins) + len(outs)
        seq = 0
        biz_date = getattr(self, "_adjust_run_date", "") or self._target_date()
        try:
            from poc_outbound import PocClient, ANCHORS
            rt = dict(self.cfg["runtime"])
            rt["dry_run"] = False
            want_save = bool(getattr(self, "_adjust_run_save", False))
            want_approve = bool(getattr(self, "_adjust_run_approve", False)) and want_save
            rt["save_document"] = want_save
            # 默认只保存草稿不自动审核：未勾『保存草稿』时强制关闭审核
            rt["approve_document"] = want_approve
            if want_approve and not want_save:
                self._log("[安全] 未勾选保存草稿，已强制关闭『审核』（默认只保存草稿）。")
            client = PocClient(rt, ANCHORS, full_cfg=self.cfg)
            client.attach()
            client.doc_date = biz_date
            self._log(f"[补平] POC 连接成功，业务日期={client.doc_date}，"
                      f"保存={rt['save_document']} 审核={rt['approve_document']}，"
                      f"调减出库方式={'领用出库' if getattr(self, '_adjust_run_issue_outbound', False) else '其他出库'}")
            # 看门狗：分级探测 + 忙碌等待自动恢复（进程消失/句柄失效/长时间无响应才暂停）
            _wd = self._start_client_watchdog(client)
            if tp is not None:
                _sm0 = tp.summary()
                if _sm0.get("done") or _sm0.get("entered"):
                    self._log(f"[断点续跑] 跳过已完成 {_sm0['done']} 条、本次待执行 {total - _sm0['done']} 条"
                              + (f"（其中已录入待保存 {_sm0['entered']} 条将重新录入）" if _sm0.get("entered") else ""))

            def _check_one(it, got):
                wb = client._norm_batch(it["batch_no"])
                match = [g for g in got if g["batch"] == wb]
                if match and it.get("grade"):
                    g_same = [g for g in match
                              if client._grade_eq(it.get("grade"), g.get("grade"))]
                    if g_same:
                        match = g_same
                if not match:
                    return "未核到：列表里无此批号，可能未保存成功"
                g = match[0]
                prob = []
                try:
                    if g["pieces"] is None or abs(g["pieces"] - float(it["pieces"])) > 0.01:
                        prob.append(f"件数不符(录{it['pieces']}/回读{g['pieces']})")
                except Exception:
                    prob.append(f"件数回读异常(录{it['pieces']}/回读{g['pieces']})")
                if not it.get("fixed_weight"):
                    try:
                        want_w = float(it.get("weight") or 0)
                        tol = max(1.0, want_w * 0.02)
                        if g["weight"] is None or abs(g["weight"] - want_w) > tol:
                            prob.append(f"重量不符(录{it['weight']}/回读{g['weight']})")
                    except Exception:
                        prob.append(f"重量回读异常(录{it['weight']}/回读{g['weight']})")
                st = (g.get("status") or "").strip()
                tail = f"[{st}]" if st else ""
                if prob:
                    return "；".join(prob) + f" {tail}".rstrip()
                return f"已核对 {g['pieces']}件/{g['weight']}kg {tail}".strip()

            def _fail_item(kind, item, reason, shot=True):
                """标记单条失败：自动截屏（存日志同目录）+ 写日志 + 进度文件标『失败+原因』+ 留在待重跑清单。"""
                path = self._adjust_fail_shot(item.get("batch_no", ""), reason) if shot else ""
                full_reason = f"{reason}" + (f"｜截图={os.path.basename(path)}" if path else "")
                self._log(f"  [补平失败] {item.get('batch_no')}（{item.get('grade', '')}）"
                          f"{item.get('pieces')}件：{reason}"
                          + (f"  截图={os.path.basename(path)}" if path else ""))
                failed.append((item["batch_no"], full_reason))
                if tp is not None:
                    try:
                        tid = item.get("_task_id")
                        if tid is not None:
                            tp.mark_failed(tid, full_reason)
                    except Exception:
                        pass

            def _ensure_doc(kind, item):
                """确保当前单据窗已打开；未打开则带重试（3 次、包含式标题匹配、超时 8s）打开。
                每次重试失败都会截屏+记 adjust_error.log；3 次都失败抛 AdjustDocOpenError。"""
                cur = getattr(client, "adjust_doc", None)
                if (cur is not None and client._doc_window_alive(cur)
                        and getattr(client, "adjust_kind", "") == kind):
                    return
                client.open_adjust_doc(kind, attempts=3, wait_sec=8.0,
                                       on_fail_shot=lambda why, b=item.get("batch_no", ""):
                                           self._adjust_fail_shot(b, why))

            def _process(kind, items):
                nonlocal seq, no
                if not items:
                    return
                tag = "补入" if kind == "inbound" else "调减"
                # 1) 台账去重：今天已经补平过的批号（同方向同件数）不再重复建单
                keep = []
                adj_kind = "in" if kind == "inbound" else "out"
                for it in items:
                    prev = adj_ledger_get(biz_date, adj_kind, it["batch_no"], it.get("grade", ""))
                    same = False
                    if prev:
                        same = abs(float(prev.get("pieces") or 0) - float(it["pieces"])) <= 0.01
                        if it.get("weight_only"):
                            wt_i = float(it.get("weight") or 0)
                            same = same and abs(float(prev.get("weight") or 0) - wt_i) <= max(0.05, wt_i * 1e-4)
                    if same:
                        self._log(f"  [补平台账已存在] {it['batch_no']} {it['pieces']}件/{it.get('weight')}kg 已于 "
                                  f"{prev.get('ts')} 补平（单号 {prev.get('doc_no')}），跳过不重复建单")
                        skipped.append((it["batch_no"], f"台账已有单号 {prev.get('doc_no')}"))
                        if tp is not None:
                            try:
                                tid = it.get("_task_id")
                                if tid is not None:
                                    tp.mark_existing(tid, prev.get("doc_no") or "")
                            except Exception:
                                pass
                        self._adjust_mark_done(kind, it)
                        continue
                    keep.append(it)
                items = keep
                if not items:
                    self._log(f"  {tag}条目全部已在台账里，跳过建单。")
                    return
                # 2) 断点续跑防重：开单前先查 POC『同方向列表』（不限审核状态，排除作废/删除/关闭）
                #    是否已有同批号单据；已有就记为「已完成（已存在单号）」并跳过，避免重跑开出重复单
                try:
                    existing_rows = client.list_existing_docs("adjust_in" if kind == "inbound" else "adjust_out")
                except Exception as e:
                    existing_rows = []
                    self._log(f"  [防重] 查询 {tag} 列表已有单据失败（继续，但不能保证无重复）: {type(e).__name__}: {e}")
                pending = {}
                for _r in existing_rows or []:
                    pending.setdefault(_r["batch"], []).append(_r)
                if pending:
                    self._log(f"  [防重] {tag}列表已有同方向单据 {len(pending)} 个批号："
                              + "、".join(f"{b}({v[0].get('doc_no') or '无单号'},{v[0].get('status') or ''})"
                                         for b, v in list(pending.items())[:8]))
                keep = []
                for it in items:
                    b = client._norm_batch(it["batch_no"])
                    hits = pending.get(b)
                    if hits:
                        d0 = hits[0]
                        dno0 = d0.get("doc_no") or ""
                        self._log(f"  [断点续跑·已有同方向单据] {it['batch_no']} 已有单据 "
                                  f"{dno0 or '(无单号)'}（状态={d0.get('status')}），"
                                  f"记为『已完成（已存在单号）』并跳过，不重复开单")
                        skipped.append((it["batch_no"], f"已完成（已存在单号 {dno0 or '无单号'}）"))
                        if tp is not None:
                            try:
                                tid = it.get("_task_id")
                                if tid is not None:
                                    tp.mark_existing(tid, dno0)
                            except Exception:
                                pass
                        self._adjust_mark_done(kind, it)
                        continue
                    keep.append(it)
                items = keep
                if not items:
                    self._log(f"  {tag}条目均已有同方向单据/台账记录，跳过建单。")
                    return

                max_rows = self._outbound_max_rows()
                if max_rows <= 0 or max_rows > len(items):
                    chunks = [items]
                else:
                    chunks = [items[i:i + max_rows] for i in range(0, len(items), max_rows)]
                if len(chunks) > 1:
                    self._log(f"  [拆单] {tag}共 {len(items)} 条，超过单张上限 {max_rows} 条，"
                              f"自动拆成 {len(chunks)} 张单："
                              + "、".join(f"第{k}张{len(c)}条" for k, c in enumerate(chunks, 1)))
                self._log(f"准备开{'其他入库' if kind == 'inbound' else '其他出库'}单，共 {len(items)} 条"
                          + (f"，分 {len(chunks)} 张单" if len(chunks) > 1 else "") + "…")
                all_ok_items = []
                for ci, chunk in enumerate(chunks, 1):
                    part_tag = f"{tag}单第{ci}/{len(chunks)}张" if len(chunks) > 1 else f"{tag}单"
                    self._log(f"  ===== {part_tag}：{len(chunk)} 条 =====")
                    client.warnings = []
                    ok_items = []
                    doc_fail_streak = 0
                    for i, item in enumerate(chunk, 1):
                        seq += 1
                        msg_i = f"补平中… {seq}/{total}  {tag} {item['batch_no']} {item['pieces']}件"
                        self._ui(lambda s=msg_i: self.adj_stat.set(s))
                        if tp is not None:
                            try:
                                tp.set_step(f"{tag}第 {i}/{len(chunk)} 条（总 {seq}/{total}）：{item['batch_no']}",
                                            batch_no=item.get("batch_no", ""))
                            except Exception:
                                pass
                        self._log(f"  {tag} {i}/{len(chunk)}（总 {seq}/{total}）："
                                  f"{item['batch_no']} {item['pieces']} 件 / {item['weight']} kg")
                        self._refresh_progress_status(tp, prefix="补平进度")
                        # 2.1) 确保单据窗已打开；3 次重试仍失败 → 这一条标失败跳过，继续下一条
                        try:
                            _ensure_doc(kind, item)
                            doc_fail_streak = 0
                        except Exception as e:
                            _pc1 = getattr(self._resume_mod, "PocPauseError", None) if self._resume_mod is not None else None
                            if _pc1 is not None and isinstance(e, _pc1):
                                raise
                            doc_fail_streak += 1
                            why = f"{type(e).__name__}: {e}"
                            _fail_item(kind, item, f"开单窗口失败→跳过本条：{why}")
                            if doc_fail_streak >= 2:
                                for rest in chunk[i:]:
                                    _fail_item(kind, rest, f"连续开单失败，剩余条目跳过：{why}")
                                break
                            continue
                        # 2.2) 录一条；单条失败只标这一条，继续跑下一条，绝不中断整批
                        try:
                            if client.add_adjust_detail(item):   # 内含 件数>0 重量>0 断言
                                ok_items.append(item)
                                # 明细已录入并逐格回读：立即写断点（阶段=已录入待保存 + 已完成计数）
                                if tp is not None:
                                    try:
                                        tid = item.get("_task_id")
                                        if tid is not None:
                                            tp.mark_entered(tid, step=f"{tag}已录入第 {i}/{len(chunk)} 条（待保存）")
                                    except Exception:
                                        pass
                                self._refresh_progress_status(tp, prefix="补平进度")
                            else:
                                _fail_item(kind, item, "POC 存货参照未唯一匹配，已跳过，请人工核实")
                        except Exception as e:
                            _pc0 = getattr(self._resume_mod, "PocPauseError", None) if self._resume_mod is not None else None
                            if _pc0 is not None and isinstance(e, _pc0):
                                # POC 无响应/进程消失：不标失败，保持待执行，向上抛给暂停处理
                                raise
                            tb = traceback.format_exc()
                            self._log(f"  单条失败 {item['batch_no']}: {type(e).__name__}: {e!r}\n{tb}")
                            _fail_item(kind, item, f"录入明细失败：{type(e).__name__}: {e}")
                            try:
                                # 关掉残留的存货参照弹窗，避免影响下一条
                                popup = client._topmost_popup()
                                if popup is not None:
                                    btn = client._popup_btn(
                                        popup, "关闭",
                                        (client.adjust_anch.get("detail_popup") or {}).get("close_btn"))
                                    if btn:
                                        import pyautogui
                                        pyautogui.click(*btn)
                                        time.sleep(0.3)
                            except Exception:
                                pass
                            continue

                    if not ok_items:
                        ledger_ok = []
                        try:
                            client.close_adjust_doc()
                        except Exception:
                            pass
                        continue

                    # 2.3) 保存前整单复核：行数、逐行批号/规格/等级/件数/重量、底部合计，任一不符禁止保存/审核
                    try:
                        rev = client.review_adjust_doc(ok_items, log=self._log)
                    except Exception as e:
                        tb = traceback.format_exc()
                        rev = {"ok": False, "problems": [f"整单复核异常：{type(e).__name__}: {e}"],
                               "doc_sum": (0.0, 0.0), "footer": (None, None)}
                        self._log(f"  整单复核异常: {type(e).__name__}: {e!r}\n{tb}")
                    if not rev.get("ok"):
                        probs = rev.get("problems") or ["未知差异"]
                        self._log(f"  [整单复核未通过] {part_tag}禁止保存和审核，本张 {len(ok_items)} 条标记失败，"
                                  f"差异 {len(probs)} 项：")
                        for p in probs:
                            self._log(f"    - {p}")
                        shot = self._adjust_fail_shot(
                            ok_items[0].get("batch_no", "") if ok_items else "",
                            "整单复核未通过：" + (probs[0] if probs else "未知差异"))
                        if shot:
                            self._log(f"  复核失败截图：{os.path.basename(shot)}")
                        _pops = list(probs); _k = kind
                        self._ui(lambda pp=_pops, k=_k: messagebox.showerror(
                            "整单复核未通过，已禁止保存",
                            f"{'其他入库' if k == 'inbound' else '其他出库'}单整单复核未通过，已禁止保存和审核。\n"
                            f"差异明细（共 {len(pp)} 项）：\n" + "\n".join(f"· {x}" for x in pp[:20])
                            + ("\n……其余见日志" if len(pp) > 20 else "")))
                        for x in ok_items:
                            _fail_item(kind, x, "整单复核未通过，已禁止保存：" + "；".join(probs[:3]), shot=False)
                        try:
                            client.discard_doc()
                        except Exception:
                            pass
                        ledger_ok = []
                        continue
                    dpcs, dwt = rev.get("doc_sum", (0.0, 0.0))
                    ftr = rev.get("footer", (None, None))
                    fnote = (f" 底部合计OCR={ftr[0]}件/{ftr[1]}kg"
                             if rev.get("footer_checked", True) else "（其他出入库单无底栏合计框，按逐行回读合计校验）")
                    self._log(f"  [整单复核通过] {part_tag} 行数={len(ok_items)} 合计={dpcs}件/{dwt}kg"
                              f"{fnote} 逐行回读全部一致")

                    saved_ok = False
                    no = ""
                    try:
                        client.save_adjust()        # 保存前校验表头必填+复核闸门+日期（未勾保存草稿则为空操作）
                        no = client.read_adjust_doc_no()
                        doc_nos.append(no)
                        self._log(f"  [整单汇总] {part_tag} 单号={no or '(未读到)'} 行数={len(ok_items)} "
                                  f"合计={dpcs}件/{dwt}kg 逐行回读校验=通过"
                                  + (f"（拆单第{ci}/{len(chunks)}张）" if len(chunks) > 1 else "")
                                  + ("" if client.cfg["save_document"] else "（未勾保存草稿，仅停留草稿）"))
                        client.approve_adjust()     # 审核前校验表头+复核闸门+日期；默认不勾审核=空操作
                        ledger_ok = list(ok_items)  # 关单后补单号再落台账
                        saved_ok = True
                    except Exception as e:
                        tb = traceback.format_exc()
                        self._log(f"  保存/审核失败: {type(e).__name__}: {e!r}\n{tb}")
                        ledger_ok = []
                        for x in ok_items:
                            _fail_item(kind, x, f"保存/审核未完成：{type(e).__name__}: {e}", shot=False)
                        ok_items = []
                    if saved_ok:
                        for x in ok_items:
                            done.append(x["batch_no"])
                            if tp is not None:
                                try:
                                    tid = x.get("_task_id")
                                    if tid is not None:
                                        tp.mark_done(tid, doc_no=no or "")
                                except Exception:
                                    pass
                            self._adjust_mark_done(kind, x)
                            applied.append((kind, x))
                            if kind == "outbound" and (x.get("offbook") or x.get("poc_only")):
                                offbook_done.append(x)
                                self._log(f"  [账外批次已出库] 批号={x['batch_no']}（{x.get('grade', '')}）"
                                          f"调减 {x.get('pieces')} 件 / {x.get('weight')} kg"
                                          + (f"（单号 {no}）" if no else "")
                                          + ("（件数0·按重量调减）" if x.get("weight_only") else ""))
                        all_ok_items.extend(ok_items)
                        if tp is not None:
                            self._log(f"[补平进度] {tp.progress_line()}")
                        self._refresh_progress_status(tp, prefix="补平进度")
                    try:
                        client.close_adjust_doc()
                    except Exception:
                        pass
                    # 单据窗读不到单号时，用列表（批号+件数）兜底，台账里必须留下单号
                    if ledger_ok and not no:
                        try:
                            det = client.read_adjust_details(kind)
                            for x in ledger_ok:
                                hit = next((d for d in det
                                            if str(d.get("doc_no") or "").strip()
                                            and str(d.get("batch") or "").strip().upper()
                                            == str(x["batch_no"]).strip().upper()), None)
                                if hit:
                                    no = str(hit["doc_no"]).strip()
                                    self._log(f"  [单号兜底] 从列表取到单号 {no}")
                                    break
                        except Exception as e:
                            self._log(f"  [单号兜底] 列表读取失败: {type(e).__name__}: {e}")
                    if ledger_ok:
                        try:
                            ak = "in" if kind == "inbound" else "out"
                            for x in ledger_ok:
                                adj_ledger_put(biz_date, ak, x["batch_no"], x.get("grade", ""),
                                               no, x.get("pieces"), x.get("weight"))
                        except Exception as e:
                            self._log(f"  [台账] 写入失败: {type(e).__name__}: {e}")
                    for w in client.warnings:
                        self._log(f"  [提示] {w}")
                ok_items = all_ok_items
                if not ok_items:
                    return
                if not client.cfg["save_document"]:
                    self._log("  未勾选保存草稿，单据为草稿，未做列表回读核对。")
                    return
                time.sleep(1.0)
                try:
                    got = client.read_adjust_details(kind)
                except Exception as e:
                    self._log(f"  回读核对失败: {type(e).__name__}: {e!r}")
                    got = []
                self._log(f"  回读核对：列表共 {len(got)} 条明细，核对 {len(ok_items)} 条…")
                for it in ok_items:
                    res = _check_one(it, got)
                    checks.append((it["batch_no"], res))
                    self._log(f"    · {it['batch_no']}：{res}")

            def _process_outbound_via_issue(items):
                """调减出库走『领用出库』：复用标准领用出库的 开单→逐行录入→整单复核→保存→审核 流程。"""
                nonlocal no
                if not items:
                    return
                # 1) 台账去重（同其他出库调减）
                keep = []
                for it in items:
                    prev = adj_ledger_get(biz_date, "out", it["batch_no"], it.get("grade", ""))
                    same = False
                    if prev:
                        same = abs(float(prev.get("pieces") or 0) - float(it["pieces"])) <= 0.01
                        if it.get("weight_only"):
                            wt_i = float(it.get("weight") or 0)
                            same = same and abs(float(prev.get("weight") or 0) - wt_i) <= max(0.05, wt_i * 1e-4)
                    if same:
                        self._log(f"  [补平台账已存在] {it['batch_no']} {it['pieces']}件/{it.get('weight')}kg 已于 "
                                  f"{prev.get('ts')} 领用出库调减（单号 {prev.get('doc_no')}），跳过不重复建单")
                        skipped.append((it["batch_no"], f"台账已有单号 {prev.get('doc_no')}"))
                        if tp is not None:
                            try:
                                tid = it.get("_task_id")
                                if tid is not None:
                                    tp.mark_existing(tid, prev.get("doc_no") or "")
                            except Exception:
                                pass
                        self._adjust_mark_done("outbound", it)
                        continue
                    keep.append(it)
                items = keep
                if not items:
                    self._log("  调减条目全部已在台账里，跳过建单。")
                    return
                # 2) 先打开并同步『原料领用出库列表』查询日期，再走标准领用出库流程
                _list_name = str(self.cfg.get("list_window_name") or "原料领用出库列表")
                _want_sync = bool(self.cfg.get("auto_sync_poc_date", True))
                self._log(f"[领用出库调减] 调减出库改走领用出库，打开『{_list_name}』"
                          f"并同步业务日期 {biz_date}（共 {len(items)} 条）…")
                client.ensure_list_page(_list_name, timeout=15.0, retries=3,
                                        allow_reuse=True, log=self._log, raise_on_fail=True,
                                        sync_date=(biz_date if _want_sync else ""))
                res = self._process_outbound_docs(client, items, tag="领用出库(补平调减)")
                # 3) 映射回补平的完成/失败/台账/本地库存扣减结构
                doc_by_item = {}
                for d in res.get("docs") or []:
                    dn = str(d.get("doc_no") or "")
                    doc_nos.append(dn)
                    for x in d.get("items") or []:
                        doc_by_item[id(x)] = dn
                        doc_by_item[(str(x.get("batch_no")), str(x.get("grade", "")))] = dn
                for it in res.get("success") or []:
                    dn = (doc_by_item.get(id(it))
                          or doc_by_item.get((str(it.get("batch_no")), str(it.get("grade", "")))) or "")
                    done.append(it["batch_no"])
                    self._adjust_mark_done("outbound", it)
                    applied.append(("outbound", it))
                    if it.get("offbook") or it.get("poc_only"):
                        offbook_done.append(it)
                        self._log(f"  [账外批次已出库] 批号={it['batch_no']}（{it.get('grade', '')}）"
                                  f"领用出库调减 {it.get('pieces')} 件 / {it.get('weight')} kg"
                                  + (f"（单号 {dn}）" if dn else "")
                                  + ("（件数0·按重量调减）" if it.get("weight_only") else ""))
                    if dn:
                        try:
                            adj_ledger_put(biz_date, "out", it["batch_no"], it.get("grade", ""),
                                           dn, it.get("pieces"), it.get("weight"))
                        except Exception as e:
                            self._log(f"  [台账] 写入失败: {type(e).__name__}: {e}")
                for it in res.get("existing") or []:
                    skipped.append((it["batch_no"], "已完成（已存在领用出库单）"))
                    self._adjust_mark_done("outbound", it)
                for it, reason in res.get("failed") or []:
                    failed.append((str(it.get("batch_no") or ""), str(reason)))
                    self._log(f"  [补平失败] {it.get('batch_no')}（{it.get('grade', '')}）：{reason}")
                # 标准领用出库流程已做保存前整单复核与读单号；这里只记录校验结果
                for it in res.get("success") or []:
                    checks.append((it["batch_no"], "已核对 领用出库保存并复核通过"))
                if res.get("error"):
                    self._log(f"  [领用出库调减中止] {res.get('error')}")

            _process("inbound", ins)
            if outs:
                if getattr(self, "_adjust_run_issue_outbound", False):
                    _process_outbound_via_issue(outs)
                else:
                    _process("outbound", outs)

            # ===== 补平后不再去 POC 库存查询翻页回读 =====
            # 用户流程：已在 POC 导出库存表并在本软件浏览（self.poc_stock 已识别差异），
            # 补平后直接按『已保存单据』扣减本地库存基准并确认账外批次归零，不再翻页读库存查询。
            new_stock = None
            after_problems, offbook_checks = [], []
            if applied and want_save:
                new_stock, after_problems, offbook_checks = self._update_local_stock_after_adjust(
                    applied, offbook_done)
                self._log(f"补平后按已保存单据更新本地库存基准（不翻页读 POC 库存查询）："
                          f"{len(self.poc_stock) if self.poc_stock else 0} → {len(new_stock)} 个批号")
                for c in offbook_checks:
                    self._log(f"  [账外批次归零核对] 批号={c['batch']} 调减 {c['pieces']} 件 / {c['weight']} kg → "
                              f"按已保存单据扣减后本地结存 {c['left_pieces']} 件 / {c['left_weight']} kg："
                              + ("已归零 ✔" if c["zero"] else "未归零 ✗"))
                for p in after_problems:
                    self._log(f"  [补平后基准核对差异] {p}")
            elif offbook_done and not want_save:
                self._log("[提示] 未勾选保存草稿，账外批次未落单，未确认归零。")
            self._applied_local_stock = new_stock
            self._post_local_problems = list(after_problems)
            self._last_applied_items = list(applied)
            self._offbook_done_items = list(offbook_done)

            msg = (f"补平结束：成功 {len(done)} 条，失败 {len(failed)} 条，"
                   f"台账已有/已有未审核单跳过 {len(skipped)} 条，"
                   f"重量尾差 {len(plan['weight_tail'])} 条未处理。")
            if offbook_done:
                chk_map = {c["batch"]: c for c in offbook_checks}
                _om = "领用出库" if getattr(self, "_adjust_run_issue_outbound", False) else "其他出库"
                msg += f"\n\n【账外批次已出库】表格无此批号，{_om}全额调减 {len(offbook_done)} 条："
                for it in offbook_done:
                    b = str(it.get("batch_no", "")).strip().upper()
                    line = (f"\n  · {b}（{it.get('grade', '')}）：调减 {it.get('pieces')} 件 / "
                            f"{it.get('weight')} kg")
                    if it.get("weight_only"):
                        line += "（POC 件数0，按重量调减）"
                    c = chk_map.get(b)
                    if c:
                        line += (f" → 结存 {c['left_pieces']} 件 / {c['left_weight']} kg"
                                 + ("（已归零 ✔）" if c["zero"] else "（未归零 ⚠）"))
                    elif not want_save:
                        line += "（未保存草稿，未确认）"
                    msg += line
            if doc_nos:
                msg += "\n单号：" + "、".join(n or "(未读到)" for n in doc_nos)
            if skipped:
                msg += "\n跳过：" + "、".join(f"{b}（{r}）" for b, r in skipped)
            if failed:
                msg += "\n失败明细（截图与原因已记入 adjust_error.log）：\n" + "\n".join(
                    f"  · {b}：{r}" for b, r in failed)
            if checks:
                bad = [c for c in checks if not c[1].startswith("已核对")]
                msg += f"\n回读核对 {len(checks)} 条，相符 {len(checks) - len(bad)} 条，待查 {len(bad)} 条。"
                if bad:
                    msg += "\n" + "\n".join(f"  · {b}：{r}" for b, r in bad)
            n_rem = sum(len(v) for v in self._adjust_fail_plan.values())
            if n_rem:
                msg += f"\n\n还有 {n_rem} 条未完成/失败，可点『重跑失败条目』只重跑这些行。"
            self._log(msg)
            self._ui(lambda: messagebox.showinfo("补平完成", msg))
        except Exception as e:
            tb = traceback.format_exc()
            _pause_cls = getattr(self._resume_mod, "PocPauseError", None) if self._resume_mod is not None else None
            if _pause_cls is not None and isinstance(e, _pause_cls):
                # POC 真异常（进程消失/句柄失效/持续超过忙碌等待上限）：暂停；全屏截图 + 进度口径与日志一致
                rep = self._pause_report(tp, e, "补平", fallback_rows=total)
                msgp = rep["msg"] + "\n\n重启后可续跑：重新打开助手会提示『从断点继续 / 只重跑失败条目 / 重新开始』。"
                self._ui(lambda m=msgp: messagebox.showwarning("已暂停，进度已保存", m))
                return
            why = ""
            try:
                import poc_com
                why = poc_com.describe(e)
            except Exception:
                why = f"{type(e).__name__}: {e!r}"
            self._log(f"[补平失败] {why}\n{type(e).__name__}: {e!r}\n{tb}")
            try:
                if self._log_manager is not None:
                    self._log_manager.append_error_event("[补平异常堆栈]\n" + tb, log_dir=self._log_dir())
                else:
                    with open(os.path.join(self._log_dir(), "adjust_error.log"), "a", encoding="utf-8") as f:
                        f.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + "\n" + tb + "\n\n")
            except Exception:
                pass
            rem = [x for k in ("inbound", "outbound") for x in self._adjust_fail_plan.get(k, [])]
            if rem:
                self._log(f"[补平中断] 剩余 {len(rem)} 条未完成，已保留在『重跑失败条目』清单："
                          + "、".join(str(x.get("batch_no", "")) for x in rem[:30]))
            smx = tp.summary() if tp is not None else {}
            self._ui(lambda r=len(rem): messagebox.showerror(
                "补平出错",
                f"补平任务中断，剩余 {r} 条未完成，可点『重跑失败条目』只重跑这些行：\n{why}\n\n"
                f"详细堆栈已写入日志与 adjust_error.log（失败截图也在同目录）"))
        finally:
            try:
                _wd2 = getattr(self, "_run_watchdog", None)
                if _wd2 is not None:
                    _wd2.stop()
                self._run_watchdog = None
            except Exception:
                pass
            remaining = [x for k in ("inbound", "outbound") for x in self._adjust_fail_plan.get(k, [])]
            self._ui(lambda: self._finish_adjust(bool(remaining), len(remaining)))

    def _update_local_stock_after_adjust(self, applied: list, offbook_done: list):
        """补平后不再去 POC 库存查询翻页回读：直接用『补平前基准 ± 本次成功条目』
        更新本地库存基准（即用户在 POC 导出并在本软件浏览的库存表口径），
        并核对账外批次结存是否归零。返回 (new_stock, problems, offbook_checks)。"""
        import copy
        base = copy.deepcopy(self.poc_stock or {})
        problems = []
        for kind, it in (applied or []):
            b = str(it.get("batch_no", "")).strip().upper()
            rec = base.get(b)
            if rec is None:
                rec = {"pieces": 0.0, "weight": 0.0, "unit_weight": None,
                       "brand": it.get("brand", ""), "spec": it.get("spec", ""),
                       "grade": it.get("grade", ""), "warehouse": it.get("warehouse", ""),
                       "name": it.get("name", ""), "rows": []}
            p = float(rec.get("pieces") or 0)
            w = float(rec.get("weight") or 0)
            ip = float(it.get("pieces") or 0)
            iw = float(it.get("weight") or 0)
            if kind == "inbound":
                rec["pieces"] = round(p + ip, 2)
                rec["weight"] = round(w + iw, 2)
            else:
                rec["pieces"] = round(p - ip, 2)
                rec["weight"] = round(w - iw, 2)
            if -0.02 < rec["pieces"] < 0:
                rec["pieces"] = 0.0
            if -0.05 < rec["weight"] < 0:
                rec["weight"] = 0.0
            if abs(rec["pieces"]) <= 0.01 and abs(rec["weight"]) <= 0.02:
                base.pop(b, None)
            else:
                base[b] = rec
        checks = []
        seen = set()
        for it in (offbook_done or []):
            b = str(it.get("batch_no", "")).strip().upper()
            if b in seen:
                continue
            seen.add(b)
            rec = base.get(b)
            gp = float(rec.get("pieces") or 0) if rec else 0.0
            gw = float(rec.get("weight") or 0) if rec else 0.0
            zero = gp <= 0.01 and gw <= 0.02
            checks.append({
                "batch": b, "grade": it.get("grade", ""),
                "pieces": it.get("pieces"), "weight": it.get("weight"),
                "left_pieces": round(gp, 2), "left_weight": round(gw, 2), "zero": zero,
            })
            if not zero:
                problems.append(f"账外批次 {b} 扣减后结存未归零：{round(gp, 2)} 件 / {round(gw, 2)} kg")
        return base, problems, checks

    def _finish_adjust(self, has_fail: bool, n_fail: int = 0):
        """收尾（UI 线程）：按钮恢复、失败条目可重跑；补平成功时直接更新本地库存基准并重新比对
        （不再去 POC『原料库存查询』翻页重读，用户已用导出表作为基准）。"""
        self._adjust_running = False
        try:
            self.retry_btn.configure(state="normal" if has_fail else "disabled")
        except Exception:
            pass
        if has_fail:
            self._log(f"有 {n_fail} 条失败/待重跑，可点『重跑失败条目』只重跑这些行。")
        new_stock = getattr(self, "_applied_local_stock", None)
        probs = list(getattr(self, "_post_local_problems", []) or [])
        if new_stock is not None:
            if probs:
                self.poc_stock_valid = False
                self.poc_stock_invalid_reason = "补平后基准核对异常：" + "；".join(probs[:5])
                self._log(f"[警告] 补平后基准核对异常，已禁用补平：{self.poc_stock_invalid_reason}")
            else:
                self.poc_stock = new_stock
                self.poc_stock_valid = True
                self.poc_stock_invalid_reason = ""
                if self.poc_stock_source == "export":
                    self.poc_stock_source = "export"
                self._log(f"补平后本地库存基准已按已保存单据更新：{len(new_stock)} 个批号"
                          f"（未翻页读取 POC 库存查询；如需最新库存请在 POC 库存查询页导出后，本页选择/导入导出表自动重读）")
        self._applied_local_stock = None
        self._post_local_problems = []
        self.reconcile()
        if has_fail:
            self.adj_stat.set(f"有 {n_fail} 条失败，可点『重跑失败条目』只重跑这些行")
        elif self.poc_stock_valid:
            self.adj_stat.set("")

    def retry_failed_adjust(self):
        plan = getattr(self, "_adjust_fail_plan", None) or {}
        ins, outs = plan.get("inbound", []), plan.get("outbound", [])
        if not ins and not outs:
            messagebox.showinfo("提示", "没有失败条目需要重跑。")
            return
        if not self.poc_stock_valid:
            self._update_adjust_buttons()
            messagebox.showwarning(
                "禁止补平",
                f"当前 POC 库存基准不可信，暂不能重跑：\n{self.poc_stock_invalid_reason or '请先重新读取/导入 POC 库存'}")
            return
        if not self.adj_apply_var.get():
            messagebox.showwarning("空跑模式", "未勾选「连接 POC 补平」，不能重跑。")
            return
        if self.adj_approve_var.get() and not self.adj_save_var.get():
            messagebox.showwarning("安全设置", "已勾选『审核』但未勾选『保存草稿』：审核前必须先保存单据。\n请先勾选『保存草稿(待审核)』或取消『审核』。")
            return
        lines = [f"  · {x.get('batch_no')} {x.get('grade', '')} {x.get('pieces', '')}件"
                 for x in (list(ins) + list(outs))[:15]]
        more = f"\n  …共 {len(ins) + len(outs)} 条" if len(ins) + len(outs) > 15 else ""
        if not messagebox.askyesno(
                "重跑失败条目",
                f"只重跑失败/未完成的行：补入 {len(ins)} 条 / 调减 {len(outs)} 条\n"
                + "\n".join(lines) + more
                + "\n\n重跑前会先查 POC 同批号同方向的已有单据（含未审核），已完成（已存在单号）的自动跳过；\n"
                  "单条仍失败只标该条、跳过继续下一条。\n确认重跑？"):
            return
        self._log(f"[重跑] 只重跑失败/未完成条目：补入 {len(ins)} 条，调减 {len(outs)} 条")
        # 断点续跑：优先沿用进度文件里『失败/待执行』的任务，只重跑这些行
        reused = False
        try:
            if self._resume_mod is not None:
                tp = self._resume_mod.TaskProgress()
                d = tp.load()
                if d and d.get("flow") == "adjust":
                    tp.attach_from_existing(d)
                    ids = tp.select_ids(d, "failed")
                    if not ids:
                        ids = tp.select_ids(d, "resume")
                    if ids:
                        tasks = tp.tasks_by_ids(ids)
                        ins2 = [t["item"] for t in tasks if t.get("kind") == "inbound"]
                        outs2 = [t["item"] for t in tasks if t.get("kind") == "outbound"]
                        if ins2 or outs2:
                            self._run_progress = tp
                            self._log(f"[重跑] 按进度文件只重跑 {len(ids)} 条（补入 {len(ins2)} / 调减 {len(outs2)}），"
                                      f"进度文件：{tp.path}")
                            self._do_adjust({"inbound": ins2, "outbound": outs2,
                                             "weight_tail": [], "manual": []}, reuse_progress=True)
                            reused = True
        except Exception as e:
            self._log(f"[重跑] 读取进度文件失败，退回按当前失败清单重跑: {type(e).__name__}: {e}")
        if not reused:
            # 没有进度文件时：把失败清单作为新进度（仅这些行）
            try:
                if self._resume_mod is not None:
                    tp = self._resume_mod.TaskProgress()
                    wh = self._task_warehouse()
                    date = self._target_date()
                    refs, rows = [], []
                    for kind, act in (("inbound", "补入"), ("outbound", "调减")):
                        for it in plan.get(kind, []) or []:
                            r = dict(it); r["_task_kind"] = kind
                            refs.append(it); rows.append(r)
                    tp.create_run("adjust", "重跑失败条目（补平）", rows, action="补平",
                                  warehouse=wh, date=date,
                                  extra={"inbound_n": len(ins), "outbound_n": len(outs),
                                         "save": bool(self.adj_save_var.get()),
                                         "approve": bool(self.adj_approve_var.get() and self.adj_save_var.get())},
                                  action_fn=lambda r: ("补入" if r.get("_task_kind") == "inbound" else "调减", wh, date))
                    for task, orig in zip(tp.data["tasks"], refs):
                        orig["_task_id"] = task["id"]
                        task["item"]["_task_id"] = task["id"]
                        task["item"]["_task_kind"] = task["kind"]
                    self._run_progress = tp
            except Exception:
                self._run_progress = None
            self._do_adjust({"inbound": list(ins), "outbound": list(outs),
                             "weight_tail": [], "manual": []}, reuse_progress=True)

    # ---------- 清单导出 ----------
    def export_csv(self):
        if not self.rows:
            messagebox.showinfo("提示", "请先读取清单")
            return
        d = self.direction.get()
        default_name = {"all": "全部出入库核对清单.csv",
                        "outbound": "出库核对清单.csv",
                        "inbound_purchase": "采购入库核对清单.csv",
                        "inbound_transfer": "调拨入库核对清单.csv"}[d]
        path = filedialog.asksaveasfilename(initialdir=HERE, initialfile=default_name,
                                            defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if not path:
            return
        core.export_checklist(self._display_rows(), path, d)
        self._log(f"已导出: {path}")
        messagebox.showinfo("完成", f"核对清单已导出:\n{path}")

    # ---------- 录入 ----------
    def _run_confirm_dialog(self, title, text, via="ui"):
        """开录前确认框：主界面直接弹；浮窗入口通过主线程同步弹（必须用户点确认才继续）。"""
        via_float = (via == "float") and (threading.current_thread() is not threading.main_thread())
        if via_float:
            try:
                return bool(self._ui_sync(lambda: messagebox.askyesno(title, text), timeout=600.0))
            except Exception as e:
                self._log(f"[浮窗启动] 实时查重确认框弹出失败/超时：{type(e).__name__}: {e}")
                return False
        return bool(messagebox.askyesno(title, text))

    @staticmethod
    def _fmt_pcs(v):
        try:
            return f"{float(v):g}"
        except Exception:
            return str(v or 0)

    @staticmethod
    def _fmt_wt(v):
        try:
            return f"{float(v):.2f}"
        except Exception:
            return str(v or 0)

    def _build_fresh_confirm_text(self, title, date, key, rows, counts, flags):
        """生成『开录前实时查重结果』确认文案：新增/已存在跳过/待确认 条数+件数+重量 + 申报合计 + 选项。"""
        c_new, c_ex, c_pd, c_tot = counts["new"], counts["existing"], counts["pending"], counts["total"]
        # 待确认细分原因
        pd = [x for x in rows if not _ra.is_recorded_state(x.get("record_state"))
              and not (x.get("record_state") == "新增" and not x.get("brand_state")
                       and not x.get("supplier_pending_block"))]
        why = {}
        for x in pd:
            k = x.get("brand_state") or ("供应商待确认" if x.get("supplier_pending_block") else "")
            k = k or x.get("record_state") or "待核对"
            why[k] = why.get(k, 0) + 1
        why_txt = ("（" + "、".join(f"{k} {v}条" for k, v in why.items()) + "）") if why else ""
        ex_ap = sum(1 for x in rows if x.get("record_state") == "已录·审核通过")
        ex_pd = sum(1 for x in rows if _ra.is_recorded_state(x.get("record_state")) and x.get("record_state") != "已录·审核通过")
        if flags.get("pv"):
            mode = "预演模式（只填不保存，不点保存/审核/不生成单号）"
        else:
            mode = (f"正式模式：保存={'是' if flags.get('save') else '否'}，"
                    f"审核={'是' if flags.get('approve') else '否'}"
                    + (f"，只录前 {int(flags.get('limit') or 0)} 条" if int(flags.get("limit") or 0) > 0 else ""))
        lines = [
            "【开录前强制实时查重结果】（已重新查询 POC 当天全部单据，不用任何本地缓存/台账状态）",
            f"方向：{title}    业务日期：{date}",
            "",
            f"● 新增（待开单）：{c_new['count']} 条 / {self._fmt_pcs(c_new['pieces'])} 件 / {self._fmt_wt(c_new['weight'])} kg",
            f"● 已存在跳过：{c_ex['count']} 条 / {self._fmt_pcs(c_ex['pieces'])} 件 / {self._fmt_wt(c_ex['weight'])} kg"
            f"（其中 审核通过 {ex_ap} 条、待审核 {ex_pd} 条）",
            f"● 待确认（不自动开单）：{c_pd['count']} 条 / {self._fmt_pcs(c_pd['pieces'])} 件 / {self._fmt_wt(c_pd['weight'])} kg{why_txt}",
            f"● 申报合计：{c_tot['count']} 条 / {self._fmt_pcs(c_tot['pieces'])} 件 / {self._fmt_wt(c_tot['weight'])} kg",
            "",
            f"录入选项：{mode}",
            "同一批号多行已按「批号+件数+重量」逐行配对核销，未核销行按新增处理，不会重复跳过或重复开单。",
            "",
            "确认开始录入吗？",
        ]
        return "\n".join(lines)

    def start_run(self, via="ui", action=None, opts=None):
        """『开始录入』主流程（主界面按钮 / 浮窗 command.json 共用同一套参数与流程）。

        关键约束：
        1) 入库类点击开始后第一步必须强制实时查询 POC 当天全部单据（不用清单/台账缓存），重算每行状态；
        2) 按批号+件数+重量逐行配对核销，同批号多行只核销对应数量，剩余行判新增；
        3) 弹确认框写明「新增 X条/件、已存在跳过 Y条、待确认 Z条」与申报合计，确认后才动手；
        4) 浮窗继承主界面当前全部选项（预演/保存/审核/只录前N/连接POC），与主界面按钮完全一致。
        """
        _from_float = (via == "float")
        _o = dict(opts or {})
        _act = str(action or "start").lower()
        if not _o.get("_qty_updates_done"):
            self._qty_updates_this_run = []

        def _say(title, text, kind="info"):
            if _from_float:
                self._log(f"[浮窗启动] {title}：{str(text).replace(chr(10), ' ')}")
                self._float_notice(f"{title}：{text}")
            else:
                getattr(messagebox, f"show{kind}")(title, text)

        def _ui_run(fn):
            if _from_float and threading.current_thread() is not threading.main_thread():
                try:
                    self.root.after(0, fn)
                except Exception:
                    pass
            else:
                fn()

        retry_rows = getattr(self, "_pending_retry_rows", None)
        self._pending_retry_rows = None
        try:
            self._resume_task_date = ""
        except Exception:
            pass
        if not self.rows:
            _say("提示", "请先读取清单")
            return
        if not _o.get("_snapshot_ok"):
            if not _from_float:
                # 主界面按钮：点按钮瞬间读取全部选项快照，后续实时查重结束回来继续沿用同一份
                try:
                    _o = self._capture_ui_run_opts()
                except Exception as e:
                    self._log(f"[开始录入] 读取主界面选项失败：{type(e).__name__}: {e}")
                    return
            else:
                # 浮窗兜底：正常由 _float_start_thread 传入主界面即时快照
                _o = dict(getattr(self, "_float_opts", None) or {})
                if "preview" not in _o:
                    _o["preview"] = bool(_o.get("preview_ui"))
                _o.setdefault("save", True)
                _o.setdefault("approve", False)
                _o.setdefault("apply", True)
            _o["_snapshot_ok"] = True
        title = str(_o.get("title") or "")
        if not title:
            try:
                title = self.record_dir.get()
            except Exception:
                title = ""
        key, kinds = RECORD_TYPES.get(title, ("outbound", ("领用", "转出")))
        if _o.get("key") and _o.get("kinds"):
            key, kinds = str(_o.get("key")), tuple(_o.get("kinds") or kinds)
        if getattr(self, "_dir_switching", False) or _o.get("dir_switching"):
            _say("正在加载本地清单", "方向切换/本地清单加载尚未完成，请稍候再开始录入。")
            return
        try:
            limit = int(_o.get("limit") or 0)
        except Exception:
            limit = 0
        _pv = bool(_o.get("preview")) or (_from_float and _act == "start_rehearsal")
        _save_rt = False if _pv else bool(_o.get("save", True))
        _approve_rt = False if _pv else bool(_o.get("approve", False) and _save_rt)
        _apply = bool(_o.get("apply", True))
        if key not in ("outbound", "inbound_purchase", "inbound_transfer", "inbound_mixed"):
            _say("流程未接入", f"「{title}」的 POC 写单流程尚未接入。")
            return
        if not _apply:
            _say("空跑", "当前未勾选「连接 POC 录入」（主界面选项），只读取/导出清单，不操作 POC。")
            return
        target_date = str(_o.get("biz_date") or "") or self._target_date()
        _inbound_key = key in ("inbound_purchase", "inbound_transfer", "inbound_mixed")

        if _inbound_key:
            # ===== 第 1 步：无条件强制实时查询 POC 当天全部单据 =====
            if not _o.get("_fresh_done"):
                self._log("[开始录入] 第1步：强制实时查询 POC 当天全部单据（不使用清单缓存状态、不使用本地台账跳过）…")
                if retry_rows:
                    self._pending_retry_rows = retry_rows
                _o["_fresh_done"] = True
                _o["_snapshot_ok"] = True
                keep_list = "原料采购入库列表" if key in ("inbound_purchase", "inbound_mixed") else "原料其它入库列表"
                _fresh_kinds = self._compare_kinds_for_rows(kinds)
                if _fresh_kinds == ["transfer"]:
                    keep_list = "原料其它入库列表"
                if _fresh_kinds:
                    self._log(f"[开始录入] 本次清单只涉及 {'、'.join(_fresh_kinds)}，跳无关方向的空列表扫描")
                _o["_fresh_kinds"] = list(_fresh_kinds) if _fresh_kinds else []

                def _resume():
                    self.start_run(via=via, action=_act, opts=_o)

                if _from_float:
                    def _resume_float():
                        threading.Thread(target=_resume, daemon=True).start()
                    self._ui(lambda on_done=_resume_float, _fk=_fresh_kinds: self.annotate_poc_records(
                        on_done=on_done, keep_list=keep_list, only_kinds=_fk))
                else:
                    self.annotate_poc_records(on_done=_resume, keep_list=keep_list, only_kinds=_fresh_kinds)
                return
            if not getattr(self, "poc_read_ok", False):
                _say("实时查重失败",
                     f"未能完成 POC 当天单据实时查询（{getattr(self, 'poc_read_error', '') or '未知原因'}），禁止开单。",
                     "warning")
                return
            fc = getattr(self, "_fresh_compare_done", None) or {}
            if fc.get("date") and fc.get("date") != target_date:
                # 业务日期在查重期间被切换：重新来一轮
                _o["_fresh_done"] = False
                self._fresh_compare_done = None
                self.start_run(via=via, action=_act, opts=_o)
                return
            # 查重刚完成：防御性检查是否还有未核对行（不允许拿待核对状态开单）
            pending_unverified = [x for x in self.rows
                                  if x.get("kind") in kinds and x.get("record_state") in ("待核对", "核对失败", "")]
            if pending_unverified:
                _say("存在待核对行",
                     f"仍有 {len(pending_unverified)} 行未完成实时核对，请重试『比对 POC 已录』或检查 POC 连接后再开始录入。",
                     "warning")
                return

            # 品牌待确认/不入库行不参与开单，但计入本次申报的「待确认」对账
            brand_blocked = [x for x in self.rows
                             if x.get("kind") in kinds and x.get("brand_state") in ("品牌待确认", "不入库-待确认", "不入库")]
            if brand_blocked:
                self._log("[品牌] 以下行待确认/不入库，不自动开单（计入待确认）：" + "、".join(
                    f"行{x.get('row')} {x.get('batch_no')}" for x in brand_blocked))
            # 数量异常分两种：
            # ① 同批号后续又来货（报表件数/重量大于 POC 原单）→ 自动按 弃审→改明细→保存→审核 更新原单；
            # ② 报表变少/跨供应商等异常 → 仍禁止自动重录，保留待确认人工处理。
            exc_rows = [x for x in self.rows if x.get("kind") in kinds and x.get("record_state") == "数量异常"]
            _upd_plan = []
            if exc_rows and not _pv and _save_rt and not _o.get("_qty_updates_done"):
                _scope_exc = [x for x in exc_rows if (not retry_rows or x in retry_rows)]
                _upd_plan = [p for p in (self._qty_exc_upgrade_plan(x) for x in _scope_exc) if p]
            if _upd_plan:
                _o["_qty_updates_done"] = True
                _o_saved = dict(_o)
                _keep_upd = "原料采购入库列表" if any(p["kind"] == "purchase" for p in _upd_plan) else "原料其它入库列表"
                self._log("[追加数量] 检测到同批号后续又来货，先按 弃审→改明细→保存→审核 更新原单："
                          + "；".join(
                              f"行{p['row'].get('row')} {p['batch']}：{p['old_pieces']:g}件/{p['old_weight']:g}kg "
                              f"→ {p['pieces']:g}件/{p['weight']:g}kg（单号 {p['doc_no']}）"
                              for p in _upd_plan))

                def _bg_upd(_plan=list(_upd_plan), _opts=_o_saved, _keep=_keep_upd):
                    import traceback
                    done, fails = [], []
                    try:
                        from poc_outbound import PocInboundClient, PocTransferClient, ANCHORS
                        cls_map = {"purchase": PocInboundClient, "transfer": PocTransferClient}
                        for kind, cls in cls_map.items():
                            todo = [p for p in _plan if p["kind"] == kind]
                            if not todo:
                                continue
                            rt = dict(self.cfg["runtime"])
                            rt["dry_run"] = False
                            rt["save_document"] = True
                            rt["approve_document"] = bool(_approve_rt)
                            cl = cls(rt, ANCHORS, full_cfg=self.cfg)
                            cl.page_log = self._log
                            cl.attach()
                            for p in todo:
                                try:
                                    res = cl.update_detail_qty(
                                        p["doc_no"], p["batch"], p["grade"],
                                        p["pieces"], p["weight"],
                                        approve_after=bool(_approve_rt),
                                        expect_pieces=p["old_pieces"],
                                        expect_weight=p["old_weight"])
                                except Exception as e:
                                    res = {"ok": False, "msg": f"{type(e).__name__}: {e}"}
                                    self._log("   " + traceback.format_exc())
                                if res.get("ok"):
                                    done.append(p)
                                    self._log(f"   ✔ 行{p['row'].get('row')} {p['batch']}：{p['doc_no']} "
                                              f"{res.get('msg')}")
                                else:
                                    fails.append((p, res.get("msg")))
                                    self._log(f"   ✘ 行{p['row'].get('row')} {p['batch']}：{res.get('msg')}")
                        self._qty_updates_this_run = list(done)
                        # 更新后重新回读 POC，把新增的件数/重量同步进清单与合计
                        try:
                            det = self._fetch_poc_details(target_date, keep_list=_keep)
                            if getattr(self, "poc_read_ok", False):
                                self.poc_details = det
                                self._poc_details_date = target_date
                                self._save_poc_details_cache(det, target_date)
                                self._fresh_compare_done = {"date": target_date, "ts": time.time(),
                                                            "count": len(det or [])}
                        except Exception as e:
                            self._log(f"[追加数量] 更新后回读 POC 失败：{type(e).__name__}: {e}")

                        def _resume_upd():
                            try:
                                self._apply_record_marks(getattr(self, "poc_details", []) or [])
                            except Exception:
                                pass
                            self.start_run(via=via, action=_act, opts=_opts)

                        self._ui(_resume_upd)
                    except Exception as e:
                        self._log(f"[追加数量] 更新异常：{type(e).__name__}: {e!r}\n{traceback.format_exc()}")
                        _opts["_qty_updates_done"] = True
                        self._ui(lambda: self.start_run(via=via, action=_act, opts=_opts))

                threading.Thread(target=self._com_thread(_bg_upd, "追加数量更新"), daemon=True).start()
                return
            if exc_rows:
                _exc_lines = []
                for x in exc_rows:
                    q = x.get("qty_exc") if isinstance(x.get("qty_exc"), dict) else {}
                    _exc_lines.append(
                        f"行{x.get('row')} {x.get('batch_no')}：POC 单 {q.get('doc_no') or x.get('doc_no') or '—'} "
                        f"{q.get('poc_pieces', '—')}件/{q.get('poc_weight', '—')}kg，"
                        f"报表 {q.get('report_pieces', x.get('pieces'))}件/{q.get('report_weight', x.get('weight'))}kg")
                self._log("[数量异常] 以下行 POC 已有单但件数/重量不符（非追加来货或无法自动更新），禁止重录，请人工核对差异："
                          + "；".join(_exc_lines))

            # 本次申报范围：历史已录 + 待确认 + 前 N 条新增（limit 只截取新增行）
            if retry_rows:
                scope_rows = self._canonical_rows(retry_rows)
            else:
                scope_rows = [x for x in self.rows if x.get("kind") in kinds]
            selected_new, manifest_rows = _ra.build_manifest_scope(scope_rows, limit)
            counts = _ra.preview_counts(manifest_rows)
            flags = {"pv": _pv, "save": _save_rt, "approve": _approve_rt, "limit": limit}
            confirm_text = self._build_fresh_confirm_text(title, target_date, key, manifest_rows, counts, flags)
            self._log("[开始录入] " + confirm_text.replace("\n", " | "))
            if _from_float and retry_rows:
                self._pending_retry_rows = retry_rows
            if counts["new"]["count"] <= 0:
                upd = list(getattr(self, "_qty_updates_this_run", None) or [])
                if upd:
                    msg = ("已自动更新原单追加数量 " + str(len(upd)) + " 条："
                           + "；".join(f"行{p['row'].get('row')} {p['batch']} {p['doc_no']} "
                                      f"{p['old_pieces']:g}件→{p['pieces']:g}件" for p in upd)
                           + "；没有其他待新增行，本次不再开新单。")
                    self._log("[追加数量] " + msg)
                    self._qty_updates_this_run = []
                    return
                # 没有待新增行：仅提示结果，不动手
                _say("实时查重结果", confirm_text + "\n\n没有需要新增录入的行，本次不执行开单。")
                return
            # 不再二次弹「确认开始录入」：用户点开始/确认时已经明确确认过，实时查重结果只写日志，直接执行
            self._log(f"[开始录入] 已确认（不再二次弹窗）→ 直接执行新增 {counts['new']['count']} 条 / "
                      f"{counts['new']['pieces']:g} 件")
            use_rows = list(selected_new)
        else:
            # 出库方向保持原有清单筛选（不使用 inbound 当天入库单据比对）
            use_rows = [x for x in self.rows if x.get("kind") in kinds]
            brand_blocked = [x for x in use_rows if x.get("brand_state") in ("品牌待确认", "不入库-待确认", "不入库")]
            if brand_blocked:
                self._log("[品牌] 跳过待确认/不入库行 " + "、".join(
                    f"行{x.get('row')} {x.get('batch_no')}" for x in brand_blocked) + "（先确认品牌或整行处理）")
                use_rows = [x for x in use_rows if x not in brand_blocked]
            if retry_rows:
                _ids = {id(x) for x in self._canonical_rows(retry_rows)}
                use_rows = [x for x in self.rows if id(x) in _ids]
                if not use_rows:
                    _say("提示", "失败条目已不在当前清单中（报表可能已刷新），请先重新读取清单。")
                    return
            exc_rows = [x for x in use_rows if x.get("record_state") == "数量异常"]
            if exc_rows:
                self._log("[数量异常] 出库方向存在数量异常行，已禁止重录：" + "、".join(
                    f"行{x.get('row')} {x.get('batch_no')}" for x in exc_rows))
                use_rows = [x for x in use_rows if x.get("record_state") != "数量异常"]
            already = [x for x in use_rows if _ra.is_recorded_state(x.get("record_state"))]
            if already:
                self._log(f"跳过 {len(already)} 条 POC 已录明细（不重复录入）：" + "、".join(
                    f"{x.get('batch_no')}" for x in already))
            use_rows = [x for x in use_rows if not _ra.is_recorded_state(x.get("record_state"))]
            if retry_rows:
                for x in use_rows:
                    if x.get("record_state") == "新增":
                        x["failure_reason"] = ""
                        x["failure_detail"] = None
                        x["failure_screenshot"] = ""
            if limit > 0:
                use_rows = use_rows[:limit]
            if not use_rows:
                _say("提示", "所选明细都已在 POC 录入，无需重复补录。")
                return
            tip = (f"即将连接 POC 录入「{title}」{len(use_rows)} 条明细。\n"
                   f"录入模式={'预演模式（只填不保存，不点保存/审核/不生成单号）' if _pv else '正式模式'}，"
                   f"保存草稿={_save_rt}，审核={_approve_rt}。\n是否继续？")
            if getattr(self, "_auto_retry_confirm", False):
                self._auto_retry_confirm = False
                self._log(f"[只重跑失败条目] 自动确认：仅重跑 {len(use_rows)} 条（重跑前已实时查重，已入不重复开单）")
            elif not self._run_confirm_dialog("确认", tip, via=via):
                return
            self._active_manifest = None

        self._fresh_compare_done = None  # 本次核对已消费；下次点击开始录入必须重新实时查重
        self._run_fresh_date = target_date if _inbound_key else ""
        self._run_fresh_key = key if _inbound_key else ""
        _ui_run(lambda: self.run_btn.configure(state="disabled"))
        self._last_run_key = key
        self._last_run_title = title
        self._last_run_date = target_date
        self._log(f"本次业务日期（按界面所选页签）：{target_date}")
        if _from_float:
            self._log(f"[浮窗启动] 已下发 action={_act}（继承主界面选项）：预演={_pv}、保存={_save_rt}、"
                      f"审核={_approve_rt}、只录前N={limit}；共 {len(use_rows)} 条")
        self._log(f"[录入模式] {'预演模式（只填不保存）' if _pv else '正式模式'}"
                  f"（保存草稿={_save_rt}，审核={_approve_rt}）")

        # 采购入库/合并：按供应商分组拆单；调拨单独一组
        groups = None
        no_sup = []
        transfer_rows = []
        if key in ("inbound_purchase", "inbound_mixed"):
            groups = {}
            guessed = []
            src = use_rows if key == "inbound_purchase" else [x for x in use_rows if x.get("kind") == "purchase"]
            for x in src:
                sup = (x.get("supplier") or "").strip()
                if not sup or x.get("supplier_pending"):
                    sup = (x.get("brand") or "").strip()
                    guessed.append(x)
                if not sup:
                    no_sup.append(x)
                    continue
                groups.setdefault(sup, []).append(x)
            if key == "inbound_mixed":
                transfer_rows = [x for x in use_rows if x.get("kind") == "transfer"]
            if guessed:
                self._log(f"[供应商] {len(guessed)} 条品牌未配映射，将用品牌名试搜，搜不到留待确认")
            if not groups and not transfer_rows and not no_sup:
                _say("提示", "这些行都取不到供应商，没法定供应商开单。请先配置品牌→供应商映射后重试。")
                return
            groups = {k: v for k, v in groups.items() if v}

        # 若从浮窗重试失败条目，恢复 pending_retry_rows 已被上层用掉，无需再写回
        if _inbound_key:
            baseline_docs = {}
            for d in (getattr(self, "poc_details", []) or []):
                _k = str(d.get("kind") or "").strip()
                _dn = str(d.get("doc_no") or "").strip()
                if _k and _dn:
                    baseline_docs.setdefault(_k, set()).add(_dn)
            baseline_rows = _ra.snapshot_detail_keys(getattr(self, "poc_details", []) or [])
            self._active_manifest = _ra.make_manifest(
                manifest_rows, date=target_date, key=key, title=title,
                flags={"pv": _pv, "save": _save_rt, "approve": _approve_rt, "limit": limit},
                baseline_docs=baseline_docs, baseline_rows=baseline_rows)
            self._log(f"[申报快照] POC 录前明细基线 {len(baseline_rows)} 行（用于录后识别新单/原单追加）")
            # 对账范围还应包含未入选但属于同一方向的待新增行？不：limit 截掉的不在申报范围
            self._log(f"[申报快照] 共 {self._active_manifest['count']} 条 / "
                      f"{self._active_manifest['pieces']:g} 件 / {self._active_manifest['weight']:.2f} kg；"
                      f"本次执行新增 {len(use_rows)} 条")
        else:
            self._active_manifest = None

        # 断点续跑：点「开始录入」先把每条拆成独立任务原子写入进度文件
        try:
            if self._resume_mod is not None and not _pv:
                _pa = self._resume_mod.TaskProgress().active()
                if _pa:
                    _sm = self._resume_mod.TaskProgress().summary(_pa)
                    if not self._run_confirm_dialog(
                            "覆盖未完成进度",
                            f"检测到上次任务「{_pa.get('title') or _pa.get('flow')}」尚未完成：\n"
                            f"已完成 {_sm['done']} 条 / 共 {_sm['total']} 条。\n\n"
                            "现在重新开始会覆盖上次未完成的进度（上次已完成记录保留在旧备份 .bak）。\n"
                            "如需接着上次继续，请取消并在重启助手时选择『从断点继续』。\n\n确认覆盖并重新开始？", via=via):
                        _ui_run(lambda: self.run_btn.configure(state="normal"))
                        return
        except Exception:
            pass
        self._manual_weight_reminders = []
        self._run_flags = {"from_float": bool(_from_float), "pv": bool(_pv),
                           "save": bool(_save_rt and not _pv), "approve": bool(_approve_rt and not _pv)}
        self._begin_run_tracking(f"{title}")
        self._run_progress = None
        try:
            if self._resume_mod is not None:
                tp = self._resume_mod.TaskProgress()
                wh = self._task_warehouse()
                all_task_rows = []
                if key == "outbound":
                    all_task_rows = list(use_rows)
                    flow, title2, action = "outbound", "领用出库", "领用出库"
                    action_fn = lambda r: ("领用出库", wh, target_date)
                elif key == "inbound_purchase":
                    all_task_rows = [r for v in (groups or {}).values() for r in v] + list(no_sup or [])
                    flow, title2, action = "inbound_purchase", "采购入库", "采购入库"
                    action_fn = lambda r: ("采购入库", wh, target_date)
                elif key == "inbound_transfer":
                    all_task_rows = list(use_rows)
                    flow, title2, action = "inbound_transfer", "调拨入库", "调拨入库"
                    action_fn = lambda r: ("调拨入库", wh, target_date)
                else:
                    all_task_rows = [r for v in (groups or {}).values() for r in v] + list(no_sup or []) + list(transfer_rows or [])
                    flow, title2, action = "inbound_mixed", "采购+调拨入库", "入库"
                    action_fn = lambda r: ("采购入库" if r.get("kind") == "purchase" else "调拨入库", wh, target_date)
                tp.create_run(flow, title2, all_task_rows, action=action,
                              warehouse=wh, date=target_date,
                              extra={"record_title": title,
                                     "preview_mode": _pv,
                                     "save": bool(_save_rt) and not _pv,
                                     "approve": bool(_approve_rt) and not _pv},
                              action_fn=action_fn)
                for task, orig in zip(tp.data["tasks"], all_task_rows):
                    orig["_task_id"] = task["id"]
                    task["item"]["_task_id"] = task["id"]
                self._run_progress = tp
                self._log(f"[断点续跑] 已把本次「{title}」拆成 {tp.summary()['total']} 条独立任务写入进度文件：{tp.path}")
        except Exception as e:
            self._log(f"[断点续跑] 写入进度文件失败（不影响本次执行）: {type(e).__name__}: {e}")
            self._run_progress = None
        if key == "inbound_mixed":
            threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_mixed), "合并录入"),
                             args=(groups, no_sup, transfer_rows, target_date),
                             daemon=True).start()
        elif key == "inbound_purchase":
            threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_inbound), "采购录入"),
                             args=(groups, no_sup, target_date),
                             daemon=True).start()
        elif key == "inbound_transfer":
            threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_transfer), "调拨录入"),
                             args=(use_rows, target_date), daemon=True).start()
        else:
            threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_outbound), "出库录入"),
                             args=(use_rows,), daemon=True).start()

    # ---------- 业务日期 / 录入前复位 ----------
    def _com_thread(self, fn, tag):
        """把线程要跑的方法包一层 COM 初始化（每个线程独立 Init/Uninit）。"""
        def runner(*a, **kw):
            import poc_com
            with poc_com.ComSession(self._log, tag):
                return fn(*a, **kw)
        return runner

    def _cached_details_for(self, date):
        """只复用「同一业务日期」的 POC 明细缓存；跨天一律视为空，避免用前一天的数当今天。"""
        try:
            cdate, _saved = core.details_cache_meta()
        except Exception:
            cdate = ""
        if not cdate or (date and cdate[:10] != date[:10]):
            return []
        det = core.load_details_cache(date)
        # 只认有单号的真实 POC 明细；没有单号的是历史遗留的“报表行”，不能当 POC 数据算合计
        return [d for d in (det or []) if str(d.get("doc_no") or "").strip()]

    def _target_date(self):
        """一律以界面顶部选定的日期页签为准（如「12月15日」→ 2026-12-15），缺失才退回今天。"""
        from datetime import date as _date
        import poc_preflight as pf
        for text in (self.sheet_var.get(), self.cfg.get("_resolved_sheet", ""),
                     self.cfg.get("sheet_name", "")):
            d = pf.parse_date(text)
            if d:
                return d
        return _date.today().isoformat()

    def _preflight(self, client, lists, date, skip_date=False):
        """关残留单据窗 + 把列表查询日期对齐到 date；返回是否通过（False 表示不要继续录入）。
        skip_date=True 时只关残留单据窗：比对开启时随后读取前同步会统一对齐日期，避免重复关开列表。"""
        import poc_preflight as pf

        def ask(title, text):
            box = {}
            self._ui(lambda: box.setdefault(
                "v", messagebox.askyesno(title, text)))
            for _ in range(120):
                if "v" in box:
                    return box["v"]
                time.sleep(0.5)
            return False

        unattended = bool(getattr(self, "unattended_var", None) and self.unattended_var.get())
        pre = pf.Preflight(client, self.cfg, self._log, date, ask=None if unattended else ask)
        ok = pre.run(lists, skip_date=skip_date)
        self.pf_closed = list(pre.closed)
        self.pf_residues = [r["desc"] for r in pre.residues]
        self.pf_lists = dict(pre.list_dates)
        if not ok and getattr(pre, "date_error", ""):
            err = pre.date_error
            if "列表页未打开" in str(err or ""):
                self._warn_list_not_open(err)
            else:
                self._log(f"[停止] {err}")
                self._ui(lambda m=err: messagebox.showerror("POC 日期切换失败", m))
        return ok

    def _refresh_poc_details_for(self, date, keep_list=""):
        """列表日期已对齐后重新比对 POC 已录，避免拿前一天的单据做核对。
        读取前仍会按「读取前自动同步 POC 日期」开关做日期核对；日期切换失败直接停止读取。
        keep_list：本次要录入的列表，刷新结束后保持该列表已打开且日期对齐。"""
        try:
            self._log(f"按业务日期 {date} 重新读取 POC 已录明细（比对用）…")
            det = self._fetch_poc_details(date, keep_list=keep_list)
            if not getattr(self, "poc_read_ok", False):
                err = getattr(self, "poc_read_error", "") or "未知原因"
                if getattr(self, "poc_list_not_open", False):
                    self._warn_list_not_open(err)
                    return
                self._log(f"[停止读取] POC 明细读取失败：{err}")
                if getattr(self, "poc_date_sync_failed", False):
                    self._ui(lambda m=err: messagebox.showerror("POC 日期切换失败", m))
                return
            self.poc_details = det
            self._poc_details_date = date
            self._save_poc_details_cache(det, date)
            self._apply_record_marks(det)
            self._log(f"POC 已录明细重新读取完成：{len(det)} 条")
        except Exception as e:
            self._log(f"[重新比对失败] {type(e).__name__}: {e}")

    # ---------- 采购 + 调拨 合并 ----------
    def _qty_exc_upgrade_plan(self, row):
        """同批号后续追加数量：原单件数/重量 < 本次报表，且为采购/调拨入库时，生成改明细计划。
        只允许数量向上增加（后面又来货），不做向下改小或跨供应商修改。"""
        if not isinstance(row, dict) or row.get("record_state") != "数量异常":
            return None
        kind = str(row.get("kind") or "").strip().lower()
        if kind not in ("purchase", "transfer"):
            return None
        q = row.get("qty_exc") if isinstance(row.get("qty_exc"), dict) else {}
        doc_no = str(q.get("doc_no") or row.get("doc_no") or "").strip()
        batch = str(row.get("batch_no") or "").strip()
        if not doc_no or not batch:
            return None
        def _n(v):
            try:
                return float(v)
            except Exception:
                return None
        rep_p = _n(row.get("pieces")); rep_w = _n(row.get("weight"))
        old_p = _n(q.get("poc_pieces")); old_w = _n(q.get("poc_weight"))
        if None in (rep_p, rep_w, old_p, old_w):
            return None
        if rep_p <= old_p + 0.01:
            return None
        if rep_w < old_w - 0.05:
            return None
        return {
            "kind": kind, "doc_no": doc_no, "batch": batch,
            "grade": str(row.get("grade") or "").strip(),
            "pieces": rep_p, "weight": rep_w,
            "old_pieces": old_p, "old_weight": old_w,
            "row": row,
        }

    @staticmethod
    def _row_identity(r):
        """同一报表行的身份键（长跑/断点任务里的旧行对象与刷新后的新行对象比对用）。"""
        def _n(v):
            try:
                return round(float(v), 4)
            except Exception:
                return 0.0
        return (str(r.get("kind") or "").strip().lower(),
                str(r.get("row") if r.get("row") is not None else "").strip(),
                _ra.norm_batch(r.get("batch_no")),
                _n(r.get("pieces")), _n(r.get("weight")))

    def _canonical_rows(self, rows):
        """把断点/失败重跑带来的旧行对象映射成当前 self.rows 里同一行的新对象。

        实时查重只更新 self.rows，若直接拿旧引用去筛「新增」，旧行会带着过期状态被重复开单。
        先按 kind+行号+批号+件数+重量 精确匹配；行号缺失/变化时用 kind+批号+件数+重量 唯一匹配。
        """
        cur = [x for x in (self.rows or []) if x.get("kind") in ("purchase", "transfer")]
        by_id = {id(x): x for x in cur}
        by_key = {self._row_identity(x): x for x in cur}
        by_bq = {}
        for c in cur:
            k = self._row_identity(c)
            by_bq.setdefault((k[0], k[2], k[3], k[4]), []).append(c)
        out = []
        for x in (rows or []):
            c = by_id.get(id(x)) or by_key.get(self._row_identity(x))
            if c is None:
                idt = self._row_identity(x)
                lst = by_bq.get((idt[0], idt[2], idt[3], idt[4])) or []
                if len(lst) == 1:
                    c = lst[0]
            out.append(c if c is not None else x)
        return out

    def _dedupe_against_poc(self, rows, date):
        """开单前当场去重：只认刚实时查到的 POC 明细，不再用本地台账跳过。

        同批号多行必须逐行核销（每行绑定唯一 POC 明细，件数/重量精确对应）；
        一条明细只能核销一行，其余行继续作为新增进入开单，禁止批号一命中全部跳过。
        断点续跑/重跑失败传入的旧行副本先映射回当前清单的同一行，避免副本抢不到核销名额被误当新增。
        """
        import poc_preflight as _pf
        rows = list(rows or [])
        valid_details = []
        for d in (getattr(self, "poc_details", []) or []):
            if not isinstance(d, dict):
                continue
            if date and _pf is not None:
                dd = _pf.doc_date_of(d.get("doc_no"))
                if (not dd) or dd != date:
                    continue
            valid_details.append(d)
        canonical = self._canonical_rows(rows)
        canon_ids = {id(c) for c in canonical}
        idx_canon = {id(x) for x in canonical if id(x) in {id(y) for y in (self.rows or [])}}
        # 用当前清单全部入库行（含已录/数量异常的历史行）参与配对；只有当前清单里确实没有的
        # 额外行才加入，避免旧任务副本和当前行重复参赛把已录明细“抢走”。
        all_in = [x for x in (self.rows or []) if x.get("kind") in ("purchase", "transfer")]
        cur_ids = {id(x) for x in all_in}
        for x, c in zip(rows, canonical):
            if x.get("kind") in ("purchase", "transfer") and id(c) not in cur_ids and id(x) not in cur_ids:
                all_in.append(x)
                cur_ids.add(id(x))
        pair_map = _ra.classify_rows(all_in, valid_details)
        keep = []
        for x, canon in zip(rows, canonical):
            if x.get("kind") not in ("purchase", "transfer"):
                keep.append(x)
                continue
            target = canon if id(canon) in {id(y) for y in (self.rows or [])} else x
            p = pair_map.get(id(target), {"state": "new", "detail": None})
            hit = p.get("detail")
            if p.get("state") == "recorded" and hit:
                _st = _ra.record_state_for_status(hit.get("status"))
                x["record_state"] = _st
                x["doc_no"] = str(hit.get("doc_no") or "")
                x.pop("qty_exc", None)
                if canon is not x:
                    canon["record_state"] = _st
                    canon["doc_no"] = str(hit.get("doc_no") or "")
                    canon.pop("qty_exc", None)
                self._log(f"  · 批号 {x.get('batch_no')}：POC 已存在（逐行配对命中，单号 {hit.get('doc_no') or '—'}，"
                          f"状态 {str(hit.get('status') or '').strip() or '待审核'}），跳过")
                continue
            if p.get("state") == "exception" and hit:
                x["record_state"] = "数量异常"
                x["doc_no"] = str(hit.get("doc_no") or "")
                x["qty_exc"] = {
                    "doc_no": x["doc_no"], "poc_pieces": hit.get("pieces"),
                    "poc_weight": hit.get("weight"), "report_pieces": x.get("pieces"),
                    "report_weight": x.get("weight"), "via": hit.get("via") or "详情兜底",
                }
                self._log(f"  · 批号 {x.get('batch_no')}：POC 同批号尚有未核销明细但件数/重量不符，"
                          f"标数量异常并禁止重录（POC {hit.get('pieces')}件/{hit.get('weight')}kg，"
                          f"报表 {x.get('pieces')}件/{x.get('weight')}kg）")
                continue
            x["record_state"] = "新增"
            keep.append(x)
        return keep

    def _mark_rows_from_outcomes(self, runner):
        """把 InboundV2/TransferV2 每条行结果写回 TaskProgress（成功/草稿→已完成+单号；跳过→已完成(已存在)；失败→失败+原因+自动截屏）。"""
        tp = getattr(self, "_run_progress", None)
        try:
            for o in getattr(runner, "outcomes", []) or []:
                row = getattr(o, "row", None) or {}
                tid = row.get("_task_id")
                st = getattr(o, "state", "")
                dno = getattr(o, "doc_no", "") or ""
                reason = getattr(o, "reason", "") or ""
                if st == "建档失败":
                    af = row.get("archive_failure") or {}
                    shot = str(af.get("screenshot") or "").strip()
                    row["record_state"] = "建档失败"
                    row["failure_reason"] = reason or "建档失败"
                    row["failure_screenshot"] = shot
                    row["failure_detail"] = af
                    self._log(f"  [建档失败] {row.get('batch_no', getattr(o, 'batch', ''))}：{reason}")
                elif st == "暂停待录入":
                    row["record_state"] = "暂停待录入"
                    row["failure_reason"] = reason or "建档预检未通过，整批暂停"
                elif st == "失败":
                    _shot = self._failure_shot(row.get("batch_no", getattr(o, "batch", "")), reason or "录入失败")
                    if not _shot and row.get("failure_screenshot"):
                        _shot = row.get("failure_screenshot")
                    if _shot:
                        reason = reason + (f"｜截图={os.path.basename(_shot)}" if reason else f"截图={os.path.basename(_shot)}")
                    row["record_state"] = "失败"
                    row["failure_reason"] = reason or "录入失败"
                    row["failure_screenshot"] = _shot or ""
                    self._log(f"  [录入失败] {row.get('batch_no', getattr(o, 'batch', ''))}：{reason}")
                elif st == "待确认":
                    row["record_state"] = "待确认"
                    row["failure_reason"] = reason or "回读未通过，需人工确认"
                    self._log(f"  [待确认] {row.get('batch_no', getattr(o, 'batch', ''))}：{reason or '回读未通过'}")
                if tp is None or tid is None:
                    continue
                if st in ("成功", "已存草稿"):
                    tp.mark_done(tid, doc_no=dno, note=("草稿" if st == "已存草稿" else ""))
                elif st == "跳过":
                    if "已存在" in reason or "已有" in reason or dno:
                        tp.mark_existing(tid, dno)
                    else:
                        tp.mark_done(tid, doc_no=dno, note=f"跳过：{reason}")
                elif st in ("失败", "建档失败", "待确认"):
                    tp.mark_failed(tid, reason or ("待确认" if st == "待确认" else "录入失败"))
        except Exception as e:
            self._log(f"[断点续跑] 回写采购/调拨任务状态失败: {type(e).__name__}: {e}")
        try:
            self._ui(lambda: self._render())
        except Exception:
            pass

    def _mark_dedupe_rows_done(self, rows):
        """去重阶段被标『已录』的行（台账/POC 已存在）写回进度：已完成（已存在单号）。"""
        tp = getattr(self, "_run_progress", None)
        if tp is None:
            return
        for x in rows or []:
            try:
                tid = x.get("_task_id")
                if tid is not None and _ra.is_recorded_state(x.get("record_state")):
                    tp.mark_existing(tid, str(x.get("doc_no") or ""))
            except Exception:
                pass

    def _settle_readback(self, runner, date, kind):
        """按单号回读结果给行定终态：成功→已录+单号+写台账；失败→录入待确认。"""
        import poc_ledger
        ok_n = bad_n = 0
        for chk in getattr(runner, "row_checks", []) or []:
            o = chk.get("outcome")
            row = getattr(o, "row", None) or {}
            if chk.get("ok"):
                row["record_state"] = "已录"
                row["doc_no"] = getattr(o, "doc_no", "") or ""
                dno = str(getattr(o, "doc_no", "") or "").strip()
                try:
                    import poc_preflight as _pf
                    dd = _pf.doc_date_of(dno) if dno else ""
                except Exception:
                    dd = ""
                if date and (not dd or dd != date):
                    # 单号日期与业务日期不符（或读不出）不写台账，避免把脏单号带进防重台账
                    self._log(f"[跨日保护] 回读单号 {dno or '空'} 日期 {dd or '未知'} ≠ 业务日期 {date}，"
                              f"批号 {row.get('batch_no', '')} 未写入台账")
                else:
                    poc_ledger.put(date, row.get("batch_no"), row.get("grade"),
                                   dno, row.get("pieces"),
                                   row.get("weight"), kind)
                ok_n += 1
            else:
                row["record_state"] = "录入待确认"
                bad_n += 1
        if ok_n or bad_n:
            self._log(f"按回读定终态：已录 {ok_n}、录入待确认 {bad_n}（同日台账已更新）")
            self._ui(lambda: self._render())

    def _run_mixed(self, groups, no_sup, transfer_rows, date=""):
        """一张清单里既有采购入库又有调拨转入：先按供应商录采购单，再录调拨单。"""
        self._in_mixed_sub = True
        self._stage_runner_inbound = None
        self._stage_runner_transfer = None
        try:
            date = date or self._target_date()
            _pv, _save_rt, _approve_rt = self._effective_run_flags()
            res_in = None
            res_tr = None
            if groups or no_sup:
                self._log("—— 第 1 步：采购入库 ——")
                res_in = self._run_inbound(groups, no_sup, date)
            if res_in == "stopped":
                self._log("—— 采购+调拨合并录入：采购入库已急停，不继续调拨入库 ——")
                return
            if res_in == "blocked":
                self._log("—— 采购+调拨合并录入：建档预检未通过，已暂停，不继续调拨入库 ——")
                self._notify_manual_weight_reminders()
                if not _pv:
                    self._finish_inbound_run_and_report(
                        [getattr(self, "_stage_runner_inbound", None)],
                        getattr(self, "_last_run_key", "inbound_mixed"),
                        getattr(self, "_last_run_title", "采购+调拨入库（合并·默认）"), date)
                return
            if res_in == "after_current":
                self._log("—— 采购+调拨合并录入：已按『本单录完后停止』在采购入库完成后停止，不继续调拨入库 ——")
                self._notify_manual_weight_reminders()
                if not _pv:
                    self._finish_inbound_run_and_report(
                        [getattr(self, "_stage_runner_inbound", None)],
                        getattr(self, "_last_run_key", "inbound_mixed"),
                        getattr(self, "_last_run_title", "采购+调拨入库（合并·默认）"), date)
                return
            if transfer_rows:
                self._log("—— 第 2 步：调拨入库(转入) ——")
                res_tr = self._run_transfer(transfer_rows, date)
                if res_tr == "stopped":
                    self._log("—— 采购+调拨合并录入：调拨入库已急停，保留断点 ——")
            self._log("—— 采购+调拨合并录入结束 ——")
            self._notify_manual_weight_reminders()
            if not _pv:
                self._finish_inbound_run_and_report(
                    [getattr(self, "_stage_runner_inbound", None), getattr(self, "_stage_runner_transfer", None)],
                    getattr(self, "_last_run_key", "inbound_mixed"),
                    getattr(self, "_last_run_title", "采购+调拨入库（合并·默认）"), date)
        except Exception as e:
            import traceback
            self._log(f"合并录入出错: {type(e).__name__}: {e!r}\n{traceback.format_exc()}")
        finally:
            self._in_mixed_sub = False
            self.root.after(0, lambda: self.run_btn.configure(state="normal"))

    def _save_preview_text(self, label, text):
        try:
            day = datetime.now().strftime("%Y-%m-%d")
            folder = os.path.join(HERE, "_poc_data", "preview_reports", day)
            os.makedirs(folder, exist_ok=True)
            safe = re.sub(r'[\\/:*?"<>|\s]+', "_", str(label or "预演"))[:40]
            path = os.path.join(folder, f"预演比对报告_{datetime.now().strftime('%H%M%S_%f')}_{safe}.txt")
            with open(path, "w", encoding="utf-8") as f:
                f.write(text)
            return path
        except Exception as e:
            self._log(f"  [提示] 预演报告写文件失败：{e}")
            return ""

    @staticmethod
    def _rev_cell(row, col):
        v = (row or {}).get(col)
        if isinstance(v, dict):
            v = v.get("value")
        return "" if v is None else str(v).strip()

    def _build_outbound_preview_report(self, items, rev, part):
        rows = rev.get("rows") or {}
        lines = [
            f"【预演模式比对报告】方向：{part}  时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            "说明：已完整执行开单/表头/逐行录入/整单复核回读，停在保存前；未点保存、未点审核、未生成单号，结束后关闭未保存窗体。",
            "",
            "逐行比对：",
        ]
        all_ok = True
        rep_p = rep_w = act_p = act_w = 0.0
        matched = 0
        for i, it in enumerate(items, 1):
            batch = str(it.get("batch_no") or "").strip()
            wp = float(it.get("pieces") or 0)
            ww = float(it.get("weight") or 0)
            rep_p += wp; rep_w += ww
            row = rows.get(i) or rows.get(str(i)) or {}
            if not row:
                all_ok = False
                lines.append(f"第{i}行 批号 {batch}｜报表值：{wp:g} 件 / {ww:.2f} kg → 实填值：未读到对应行 → 是否一致：否")
                continue
            matched += 1
            gb = self._rev_cell(row, "批号")
            try:
                gp = float(self._rev_cell(row, "件数").replace(",", "") or 0)
            except Exception:
                gp = 0.0
            try:
                gw = float(self._rev_cell(row, "重量").replace(",", "") or 0)
            except Exception:
                gw = 0.0
            act_p += gp; act_w += gw
            ok = (not gb or gb.strip() == batch) and abs(gp - wp) <= 0.011 \
                 and abs(gw - ww) <= max(0.011, abs(ww) * 0.001)
            if not ok:
                all_ok = False
            lines.append(f"第{i}行 批号 {batch}｜报表值：{wp:g} 件 / {ww:.2f} kg → "
                         f"实填值：{gp:g} 件 / {gw:.2f} kg → 是否一致：{'是' if ok else '否'}")
        count_ok = len(rows) == len(items) and matched == len(items)
        pcs_ok = abs(act_p - rep_p) <= 0.011
        wt_ok = abs(act_w - rep_w) <= max(0.011, abs(rep_w) * 0.001)
        if not (count_ok and pcs_ok and wt_ok):
            all_ok = False
        if not rev.get("ok", False):
            all_ok = False
            for p in rev.get("problems") or []:
                lines.append(f"整单复核问题：{p}")
        lines.extend([
            "",
            "总计比对：",
            f"条数：报表值 {len(items)} 条 → 实填值 {len(rows)} 条（匹配 {matched} 条）→ 是否一致：{'是' if count_ok else '否'}",
            f"件数合计：报表值 {rep_p:g} → 实填值 {act_p:g} → 是否一致：{'是' if pcs_ok else '否'}",
            f"重量合计：报表值 {rep_w:.2f} kg → 实填值 {act_w:.2f} kg → 是否一致：{'是' if wt_ok else '否'}",
            f"结论：{'通过（逐行与总计全部一致，未保存）' if all_ok else '不通过（存在不一致，未保存）'}",
        ])
        return {"ok": bool(all_ok), "text": "\n".join(lines)}

    def _preview_popup(self, ok, report_text, path="", title="预演比对报告"):
        """预演结束提示：明确通过/不通过与报告路径；完整报告已写日志和 txt 文件。"""
        text = str(report_text or "")
        tail = text[-2500:] if len(text) > 2500 else text
        manual = ("需人工补填重量" in text)
        head = ("⚠ 预演完成（有 AA/AAA 定重行重量未带出，需人工补填；未保存、未审核、未生成单号）" if (ok and manual)
                else ("✔ 预演通过（逐行与总计全部一致，未保存、未审核、未生成单号）" if ok
                      else "✘ 预演未通过（存在不一致，未保存、未审核、未生成单号）"))
        body = head + "\n\n" + tail + (f"\n\n报告文件：{path}" if path else "")
        def _show():
            if ok:
                messagebox.showinfo(title, body)
            else:
                messagebox.showwarning(title, body)
        try:
            self._ui(_show)
        except Exception:
            pass

    def _collect_manual_weight(self, runner, stage):
        """收集 AA/AAA 定重报表漏填重量、POC 未自动带出的行；不中止流程，等全部入库结束后统一提示。"""
        if not hasattr(self, "_manual_weight_reminders") or self._manual_weight_reminders is None:
            self._manual_weight_reminders = []
        try:
            for x in getattr(runner, "manual_weight_batches", []) or []:
                item = (stage, x.get("row"), str(x.get("batch") or "").strip(), x.get("pieces"))
                if item not in self._manual_weight_reminders:
                    self._manual_weight_reminders.append(item)
        except Exception:
            pass

    def _notify_manual_weight_reminders(self):
        """全部入库结束后提示哪些 AA/AAA 定重行 POC 没自动带出重量，需人工补填。"""
        items = list(getattr(self, "_manual_weight_reminders", []) or [])
        if not items:
            return
        lines = []
        for stage, row, batch, pieces in items:
            try:
                pcs = f"{float(pieces):g} 件"
            except Exception:
                pcs = f"{pieces} 件"
            lines.append(f"· {stage} 行{row if row not in (None, '') else '-'} 批号 {batch}（{pcs}）")
        msg = ("以下 AA/AAA 定重行报表漏填重量，POC 填件数后没有自动带出重量；已继续录完，请人工补填重量：\n\n"
               + "\n".join(lines))
        self._log("  [需人工补填重量] " + "；".join(f"{b}（{p}件）" for _, _, b, p in items))
        try:
            self._ui(lambda: messagebox.showwarning("重量待人工补填", msg))
        except Exception:
            pass

    @staticmethod
    def _outcome_totals(outcomes):
        def agg(states):
            n = 0
            pcs = 0.0
            wt = 0.0
            for o in outcomes:
                if o.state in states:
                    n += 1
                    pcs += float((o.row or {}).get("pieces") or 0)
                    wt += float((o.row or {}).get("weight") or 0)
            return n, pcs, wt
        return agg

    def _runner_kind(self, runner):
        return "transfer" if runner.__class__.__name__ == "TransferV2" else "purchase"

    def _poc_docs_for_merge(self, kind="purchase"):
        """从最新实时查重明细汇总当天已有采购入库单（单号/供应商/状态/批号），供同厂家并入原单。"""
        docs = {}
        for d in (getattr(self, "poc_details", []) or []):
            k = str(d.get("kind") or "").strip().lower()
            if k != kind:
                continue
            doc_no = str(d.get("doc_no") or "").strip()
            if not doc_no:
                continue
            it = docs.setdefault(doc_no, {"doc_no": doc_no, "supplier": "", "status": "", "batches": []})
            sup = str(d.get("supplier") or "").strip()
            if sup and not it["supplier"]:
                it["supplier"] = sup
            st = str(d.get("status") or "").strip()
            if st and not it["status"]:
                it["status"] = st
            b = str(d.get("batch") or "").strip()
            if b:
                it["batches"].append(b)
        return sorted(docs.values(), key=lambda x: x["doc_no"])

    def _verify_outcome_in_post(self, o, row, post_rows, new_docs, approve_expected, new_keys=None):
        """保存/审核后回读 POC 列表：单号存在、批号匹配、件数重量一致、单据状态与选项一致才算成功。
        new_docs：本次 POC 新增单号或原单追加涉及单号；new_keys：本次实际新增/追加上去的明细行身份键集合。"""
        doc = str(getattr(o, "doc_no", "") or "").strip()
        batch = getattr(o, "batch", "") or row.get("batch_no") or ""
        if not doc:
            return False, "POC 未生成单号", None
        if doc not in set(new_docs or ()):
            return False, f"单号 {doc} 不在本次 POC 新增/追加涉及单号中（未保存成功或并非本次新录）", None
        cands = [d for d in (post_rows or [])
                 if str(d.get("doc_no") or "").strip() == doc
                 and _ra.norm_batch(d.get("batch")) == _ra.norm_batch(batch)]
        if new_keys is not None:
            nks = set(new_keys)
            cands = [d for d in cands if _ra.detail_row_key(d) in nks]
            # 若该单号是旧单，必须命中本次新增/追加明细键（防止把旧明细误当成功）
            if not cands:
                return (False, f"单号 {doc} 本次 POC 新增/追加明细中查不到批号 {batch}"
                               f"（可能未保存成功或仍是旧明细）", None)
        if not cands:
            return False, f"POC 列表新增/追加单号 {doc} 中查不到批号 {batch}", None
        hit = next((d for d in cands if _ra.qty_equal_report_detail(row, d)), None)
        if hit is None:
            d = cands[0]
            return False, (f"单号 {doc} 批号 {batch} 件数/重量不一致："
                           f"POC {d.get('pieces')}件/{d.get('weight')}kg，报表 {row.get('pieces')}件/{row.get('weight')}kg"), d
        _bs_ok, _bs_why = _ra.brand_supplier_check(row, hit, getattr(self, "cfg", None))
        if not _bs_ok:
            return False, f"单号 {doc} 批号 {batch} 品牌/供应商不符：{_bs_why}（不记成功，转人工确认）", hit
        st = str(hit.get("status") or "").strip()
        if not _ra.status_matches_option(st, approve_expected):
            exp = "审核通过" if approve_expected else "待审核"
            got = st or "空(按待审核)"
            return False, f"单号 {doc} 单据状态={got} 与所选审核={'是' if approve_expected else '否'}不一致（期望 {exp}）", hit
        return True, "", hit

    def _finalize_run_accounting(self, runners, date):
        """录后统一核对：重新读取 POC 当天列表 → 校验新单号/数量/单据状态 → 申报数对账。

        成功只认「POC 列表实际新增单号 + 批号/件数/重量一致 + 单据状态与审核选项一致」的行；
        已录（含历史已存在）+ 本次新增 + 失败 + 待确认 必须逐项等于申报总条数/件数/重量，否则判任务失败。
        """
        from poc_inbound_v2 import RowOutcome
        manifest = getattr(self, "_active_manifest", None)
        runners = [r for r in (runners or []) if r is not None]
        if not manifest:
            return None
        _pv, _save_rt, _approve_rt = self._effective_run_flags()
        mkinds = sorted({str(x.get("kind") or "").strip().lower()
                         for x in manifest.get("rows", [])
                         if str(x.get("kind") or "").strip().lower() in ("purchase", "transfer")})
        outcomes = []
        for r in runners:
            outcomes.extend(list(getattr(r, "outcomes", []) or []))
        # 录后核对只回读本次真正动过的方向：本次只录了调拨，就不必再把采购列表整页 OCR 一遍；
        # 另一个方向沿用开录前刚完成的实时查重明细，合并后刷新全部行状态（避免误把未重扫方向当新增）。
        post_kinds = sorted({str((getattr(o, "row", None) or {}).get("kind") or "").strip().lower()
                             for o in outcomes
                             if str((getattr(o, "row", None) or {}).get("kind") or "").strip().lower()
                             in ("purchase", "transfer")})
        if not post_kinds:
            post_kinds = list(mkinds)
        self._log(f"[录后核对] 保存/审核结束：只重新读取本次动过的方向（{'、'.join(post_kinds) or '无'}）"
                  "逐单核对单号/批号/件数/重量/单据状态，不再重复扫描未改动方向的整张列表…")
        post, post_ok = [], False
        try:
            try:
                post = self._fetch_poc_details(date, only_kinds=(post_kinds or None))
            except TypeError:
                # 兼容被替换成单参数签名的测试/封装
                post = self._fetch_poc_details(date)
            post_ok = bool(getattr(self, "poc_read_ok", False))
        except Exception as e:
            self._log(f"[录后核对] 读取 POC 最新列表异常：{type(e).__name__}: {e}")
            post_ok = False
        if post_ok:
            scanned = set(post_kinds or [])
            if mkinds and scanned and not set(mkinds).issubset(scanned):
                prev = list(getattr(self, "poc_details", None) or [])
                keep_other = [d for d in prev
                              if str(d.get("kind") or "").strip().lower() not in scanned]
                if keep_other:
                    post = keep_other + list(post)
                    self._log(f"[录后核对] 未改动方向沿用开录前实时明细 {len(keep_other)} 行并合并本次回读 {len(post) - len(keep_other)} 行")
            self.poc_details = post
            self._poc_details_date = date
            try:
                self._save_poc_details_cache(post, date)
            except Exception:
                pass
            # 先用最新 POC 列表刷新全部行状态（含已录·审核通过/已录·待审核 区分）
            self._apply_record_marks(post)
        else:
            self._log(f"[录后核对] 无法读取 POC 最新列表：{getattr(self, 'poc_read_error', '') or '未知原因'}；"
                      "本次保存/审核结果一律不能记成功")

        post_by_kind, actual_new_docs, actual_new_details = {}, {"purchase": set(), "transfer": set()}, {"purchase": [], "transfer": []}
        baseline = manifest.get("baseline_docs") or {}
        baseline_rows = manifest.get("baseline_rows") or []
        if post_ok:
            for d in post:
                k = str(d.get("kind") or "").strip()
                if k in ("purchase", "transfer") and str(d.get("batch") or "").strip():
                    post_by_kind.setdefault(k, []).append(d)
            if baseline_rows:
                # 明细行快照差集：既覆盖新开单，也覆盖“打开原单→弃审→追加明细→保存→审核”的并单
                added = _ra.new_details_since(post, baseline_rows)
                for d in added:
                    k = str(d.get("kind") or "").strip()
                    doc_no = str(d.get("doc_no") or "").strip()
                    if k in ("purchase", "transfer") and doc_no and str(d.get("batch") or "").strip():
                        actual_new_details[k].append(d)
                        actual_new_docs[k].add(doc_no)
            else:
                # 兼容旧清单（无明细基线）：按单号差集识别
                for k in ("purchase", "transfer"):
                    pdoc = {str(d.get("doc_no") or "").strip() for d in post if str(d.get("kind") or "").strip() == k
                            and str(d.get("doc_no") or "").strip()}
                    ndocs = pdoc - set(baseline.get(k) or ())
                    actual_new_docs[k] = ndocs
                    actual_new_details[k] = [d for d in post
                                             if str(d.get("kind") or "").strip() == k
                                             and str(d.get("doc_no") or "").strip() in ndocs
                                             and str(d.get("batch") or "").strip()]

        outcomes = []
        for r in runners:
            outcomes.extend(list(getattr(r, "outcomes", []) or []))
        outcome_by_row = {id(o.row): o for o in outcomes if getattr(o, "row", None) is not None}
        tp = getattr(self, "_run_progress", None)

        # 第一步：核对所有「保存/草稿」结果，不通过一律降为待确认
        for o in outcomes:
            row = o.row or {}
            st = getattr(o, "state", "")
            if st not in (RowOutcome.SUCCESS, RowOutcome.DRAFT):
                continue
            if not post_ok:
                ok, reason, hit = False, "录后 POC 列表回读失败，未确认成功", None
            else:
                _rk = self._runner_kind_by_row(row)
                ok, reason, hit = self._verify_outcome_in_post(
                    o, row, post_by_kind.get(_rk, []),
                    actual_new_docs.get(_rk, set()), _approve_rt,
                    new_keys={_ra.detail_row_key(d) for d in actual_new_details.get(_rk, [])})
            if ok:
                o.verified = True
                o.verify_msg = reason
                o.status_label = "审核通过" if _ra.status_category(hit.get("status")) == "approved" else "待审核"
                row["record_state"] = _ra.record_state_for_status(hit.get("status"))
                row["run_category"] = "new"
                row["doc_no"] = str(o.doc_no or "").strip()
                row.pop("failure_reason", None)
                _rk2 = self._runner_kind_by_row(row)
                _merge_tag = "并入原单" if str(o.doc_no or "").strip() in set(baseline.get(_rk2) or ()) else "POC 新增单号"
                self._log(f"[录后回读] 行{row.get('row')} {row.get('batch_no')}：{_merge_tag} {o.doc_no} "
                          f"件数/重量一致，状态={o.status_label} → 成功（{row['record_state']}）")
                try:
                    import poc_ledger
                    import poc_preflight as _pf
                    dno = str(o.doc_no or "").strip()
                    dd = _pf.doc_date_of(dno) if dno else ""
                    if dno and (not date or dd == date):
                        poc_ledger.put(date, row.get("batch_no"), row.get("grade"), dno,
                                       row.get("pieces"), row.get("weight"), row.get("kind"))
                except Exception:
                    pass
                if tp is not None and row.get("_task_id") is not None:
                    try:
                        tp.mark_done(row.get("_task_id"), doc_no=str(o.doc_no or "").strip(),
                                     note=("" if o.state == RowOutcome.SUCCESS else "草稿/待审核"))
                    except Exception:
                        pass
            else:
                o.state = RowOutcome.CONFIRM
                o.reason = reason
                o.verified = False
                row["record_state"] = "待确认"
                row["run_category"] = "pending"
                row["failure_reason"] = reason
                self._log(f"[录后回读失败] 行{row.get('row')} {row.get('batch_no')}：{reason} → 不记成功，转待确认")
                if tp is not None and row.get("_task_id") is not None:
                    try:
                        tp.mark_failed(row.get("_task_id"), reason)
                    except Exception:
                        pass

        # 第二步：给本次申报范围内所有行落四类结果（已录/新增/失败/待确认）
        for x in manifest.get("rows", []):
            o = outcome_by_row.get(id(x))
            pre = str(x.get("pre_state") or "")
            if o is not None:
                st = getattr(o, "state", "")
                if st in (RowOutcome.SUCCESS, RowOutcome.DRAFT) and getattr(o, "verified", False):
                    continue  # 已在上一步记为 new
                if st in (RowOutcome.FAILED, RowOutcome.ARCHIVE_FAILED):
                    x["record_state"] = "建档失败" if st == RowOutcome.ARCHIVE_FAILED else "失败"
                    x["run_category"] = "failed"
                elif st == RowOutcome.SKIPPED:
                    why = str(getattr(o, "reason", "") or "")
                    if ("未保存" in why) or ("出错" in why):
                        x["record_state"] = "失败"
                        x["run_category"] = "failed"
                    elif ("已存在" in why) or ("已有" in why):
                        x["record_state"] = "已录·待审核" if not _ra.is_recorded_state(x.get("record_state")) else x["record_state"]
                        x["run_category"] = "existing"
                    else:
                        x["record_state"] = "待确认"
                        x["run_category"] = "pending"
                        x["failure_reason"] = why or "跳过，待人工确认"
                else:
                    # 暂停待录入 / 待确认 / 未执行
                    x["record_state"] = "待确认"
                    x["run_category"] = "pending"
                    x["failure_reason"] = str(getattr(o, "reason", "") or "待确认")
                continue
            # 本次没有产生录入结果的行（历史已录/数量异常/品牌待确认/limit外未执行）
            if _ra.is_recorded_state(pre):
                if _ra.is_recorded_state(x.get("record_state")):
                    x["run_category"] = "existing"
                else:
                    x["record_state"] = "待确认"
                    x["run_category"] = "pending"
                    x["failure_reason"] = "原已录单据在录后实时核对中未找到（可能被删除/改动）"
            elif pre in ("数量异常", "品牌/供应商不符"):
                x["record_state"] = pre
                x["run_category"] = "pending"
                if pre == "品牌/供应商不符":
                    x["failure_reason"] = "批号已存在但品牌/供应商不一致，禁止重开单"
            elif x.get("brand_state") in ("品牌待确认", "不入库-待确认", "不入库"):
                x["record_state"] = "待确认"
                x["run_category"] = "pending"
            else:
                x["record_state"] = "待确认"
                x["run_category"] = "pending"
                if pre == "新增":
                    x["failure_reason"] = "本次未执行/无录入结果，待确认"

        # 第三步：申报数与四类结果逐项对账 + 成功单号与 POC 实际新增单号核对
        rec = _ra.reconcile_manifest(manifest.get("rows", []), {
            "count": manifest.get("count"), "pieces": manifest.get("pieces"), "weight": manifest.get("weight")})
        problems = list(rec.get("problems") or [])
        diff_rows = list(rec.get("diff_rows") or [])
        success_outs = [o for o in outcomes if getattr(o, "state", "") in (RowOutcome.SUCCESS, RowOutcome.DRAFT)
                        and getattr(o, "verified", False)]
        success_docs = {str(o.doc_no or "").strip() for o in success_outs if str(o.doc_no or "").strip()}
        actual_all = set(actual_new_docs.get("purchase") or ()) | set(actual_new_docs.get("transfer") or ())
        if post_ok:
            extra_docs = sorted(actual_all - success_docs)
            miss_docs = sorted(success_docs - actual_all)
            if extra_docs:
                problems.append(f"账不平：POC 实际新增/追加涉及 {len(extra_docs)} 张单号未记成功：{'、'.join(extra_docs)}")
            if miss_docs:
                problems.append(f"账不平：成功单号 {len(miss_docs)} 张不在 POC 本次新增/追加列表：{'、'.join(miss_docs)}")
            post_new_rows = [d for d in (actual_new_details.get("purchase", []) + actual_new_details.get("transfer", []))
                             if str(d.get("doc_no") or "").strip() and str(d.get("kind") or "").strip() in ("purchase", "transfer")]
            succ_rows = [x for x in manifest.get("rows", []) if x.get("run_category") == "new"]
            ss = _ra.sum_rows(succ_rows)
            ps = _ra.sum_rows(post_new_rows)
            if (ss["count"] != ps["count"] or abs(ss["pieces"] - ps["pieces"]) > 0.01
                    or abs(ss["weight"] - ps["weight"]) > 0.01):
                problems.append(
                    f"账不平：成功 {ss['count']}条/{ss['pieces']:g}件/{ss['weight']:.2f}kg（单号 {len(success_docs)} 张）"
                    f" ≠ POC 实际新增/追加 {len(actual_all)} 张单/{ps['count']}行/{ps['pieces']:g}件/{ps['weight']:.2f}kg")
                for x in succ_rows:
                    if x not in diff_rows:
                        diff_rows.append(x)
        else:
            problems.append("账不平：录后未能读取 POC 最新列表，无法确认本次实际新增单号")

        sums = rec["sums"]
        audit = {
            "ok": not problems, "problems": problems, "diff_rows": diff_rows,
            "sums": sums, "total": rec["total"], "manifest": manifest,
            "actual_new_docs": sorted(actual_all), "success_docs": sorted(success_docs),
            "post_ok": post_ok, "date": date,
        }
        self._last_run_audit = audit
        s = sums
        if audit["ok"]:
            self._log(
                f"[对账平衡] 申报 {manifest['count']}条/{manifest['pieces']:g}件/{manifest['weight']:.2f}kg = "
                f"已录(含历史) {s['existing']['count']}条/{s['existing']['pieces']:g}件/{s['existing']['weight']:.2f}kg + "
                f"本次新增 {s['new']['count']}条/{s['new']['pieces']:g}件/{s['new']['weight']:.2f}kg + "
                f"失败 {s['failed']['count']}条/{s['failed']['pieces']:g}件/{s['failed']['weight']:.2f}kg + "
                f"待确认 {s['pending']['count']}条/{s['pending']['pieces']:g}件/{s['pending']['weight']:.2f}kg；"
                f"POC 实际新增/追加单号 {len(actual_all)} 张与成功单号 {len(success_docs)} 张一致")
        else:
            self._log("[账不平/任务失败] " + "；".join(problems))
            if diff_rows:
                self._log("  差异行：" + "；".join(_ra.describe_row(x) for x in diff_rows))
        try:
            self._ui(lambda: self._render())
        except Exception:
            pass
        if outcomes and not _pv:
            try:
                self._float_accumulate_outcomes(outcomes)
            except Exception:
                pass
        return audit

    def _runner_kind_by_row(self, row):
        k = str((row or {}).get("kind") or "").strip()
        return "transfer" if k == "transfer" else "purchase"

    def _finish_inbound_run_and_report(self, runners, key, title, date, do_summary=True):
        """入库任务统一收尾：录后回读核对 + 对账 + 结果弹窗（只在最外层调用一次）。"""
        runners = [r for r in (runners or []) if r is not None]
        audit = self._finalize_run_accounting(runners, date)
        if do_summary:
            self._schedule_task_summary(runners, key, title, date, audit=audit)
        return audit

    def _schedule_task_summary(self, runners, key, title, date, audit=None):
        """线程安全：任务结束回主线程弹结果汇总（真实新增/已录/失败/待确认 + 申报对账结论）。"""
        try:
            runners = [r for r in (runners or []) if r is not None]
            outcomes = []
            for r in runners:
                outcomes.extend(list(getattr(r, "outcomes", []) or []))
            if not outcomes and not audit:
                return
            self.root.after(0, lambda: self._open_task_summary_window(outcomes, key, title, date, audit=audit))
        except Exception as e:
            self._log(f"[结果弹窗] 调度失败：{type(e).__name__}: {e}")

    def _open_task_summary_window(self, outcomes, key, title, date, audit=None):
        """任务结束弹窗：本次新增/已录(含历史)/失败/待确认 + 申报数对账（账不平判任务失败）；失败可一键重跑。"""
        agg = self._outcome_totals(outcomes)
        leg_ok_n, leg_ok_p, leg_ok_w = agg(("成功", "已存草稿"))
        leg_fail_n, leg_fail_p, leg_fail_w = agg(("建档失败", "失败"))
        leg_pause_n, leg_pause_p, leg_pause_w = agg(("暂停待录入", "待确认"))
        leg_skip_n, leg_skip_p, leg_skip_w = agg(("跳过",))
        if isinstance(audit, dict) and audit.get("sums"):
            sums = audit["sums"]
            new_s, ex_s, fail_s, pd_s = sums["new"], sums["existing"], sums["failed"], sums["pending"]
            ok_n, ok_p, ok_w = new_s["count"], new_s["pieces"], new_s["weight"]
            ex_n, ex_p, ex_w = ex_s["count"], ex_s["pieces"], ex_s["weight"]
            fail_n, fail_p, fail_w = fail_s["count"], fail_s["pieces"], fail_s["weight"]
            pd_n, pd_p, pd_w = pd_s["count"], pd_s["pieces"], pd_s["weight"]
            tot = audit.get("total") or {"count": 0, "pieces": 0, "weight": 0}
        else:
            ok_n, ok_p, ok_w = leg_ok_n, leg_ok_p, leg_ok_w
            ex_n, ex_p, ex_w = leg_skip_n, leg_skip_p, leg_skip_w
            fail_n, fail_p, fail_w = leg_fail_n, leg_fail_p, leg_fail_w
            pd_n, pd_p, pd_w = leg_pause_n, leg_pause_p, leg_pause_w
            tot = {"count": ok_n + ex_n + fail_n + pd_n, "pieces": ok_p + ex_p + fail_p + pd_p,
                   "weight": ok_w + ex_w + fail_w + pd_w}
            audit = None
        audit_ok = True if audit is None else bool(audit.get("ok"))

        fail_items = []
        for o in outcomes:
            if o.state in ("建档失败", "失败", "暂停待录入", "待确认"):
                r = o.row or {}
                af = r.get("archive_failure") if isinstance(r.get("archive_failure"), dict) else {}
                fail_items.append({
                    "row": o.row, "line": r.get("row"), "batch": o.batch,
                    "grade": r.get("grade") or "", "pieces": r.get("pieces"), "weight": r.get("weight"),
                    "state": o.state, "reason": o.reason or r.get("failure_reason") or af.get("reason") or "",
                    "step": af.get("step") or "", "page_title": af.get("page_title") or "",
                    "category": af.get("category") or "",
                    "screenshot": af.get("screenshot") or r.get("failure_screenshot") or "",
                    "kind": r.get("kind") or "",
                })
        retry_rows = [it["row"] for it in fail_items if it.get("row") is not None
                      and it["state"] in ("建档失败", "失败", "暂停待录入")]
        self._log("—— 任务结束汇总 ——")
        if audit is None:
            self._log(f"  成功 {ok_n} 条 / {ok_p:.2f} 件 / {ok_w:.2f} kg；失败 {fail_n} 条 / {fail_p:.2f} 件 / {fail_w:.2f} kg"
                      + (f"；待确认 {pd_n} 条 / {pd_p:.2f} 件 / {pd_w:.2f} kg" if pd_n else "")
                      + (f"；跳过 {leg_skip_n} 条 / {leg_skip_p:.2f} 件 / {leg_skip_w:.2f} kg" if leg_skip_n else ""))
        else:
            self._log(f"  申报 {tot['count']} 条 / {tot['pieces']:.2f} 件 / {tot['weight']:.2f} kg = "
                      f"已录(含历史) {ex_n}/{ex_p:.2f}件/{ex_w:.2f}kg + 本次新增 {ok_n}/{ok_p:.2f}件/{ok_w:.2f}kg + "
                      f"失败 {fail_n}/{fail_p:.2f}件/{fail_w:.2f}kg + 待确认 {pd_n}/{pd_p:.2f}件/{pd_w:.2f}kg")
            self._log(f"  对账结论：{'✔ 平衡' if audit_ok else '✘ 账不平 / 任务失败'}"
                      + ("" if audit_ok else "；" + "；".join(audit.get("problems") or [])))
        for it in fail_items:
            self._log(f"    · 行{it['line']} {it['batch']} {it['state']}：{it['reason']}")
        if audit and not audit_ok:
            for x in (audit.get("diff_rows") or []):
                self._log(f"    [差异行] {_ra.describe_row(x)}")
        try:
            win = tk.Toplevel(self.root)
            win.title(f"录入结果{'（任务失败·账不平）' if audit is not None and not audit_ok else ''} · {title}")
            win.configure(bg="#FFFFFF")
            win.geometry("920x720")
            try:
                win.transient(self.root)
            except Exception:
                pass
            head = f"{date} · {title} · " + ("录入完成（对账平衡）" if audit_ok else "任务失败（账不平）")
            tk.Label(win, text=head, bg="#FFFFFF",
                     fg=("#B91C1C" if (audit is not None and not audit_ok) else uik.TEXT),
                     font=uik.F(14, "bold")).pack(anchor="w", padx=16, pady=(14, 6))
            if audit is not None:
                if audit_ok:
                    banner_txt = (f"✔ 对账平衡：申报 {tot['count']} 条 / {tot['pieces']:.2f} 件 / {tot['weight']:.2f} kg = "
                                  f"已录(含历史) {ex_n} + 本次新增 {ok_n} + 失败 {fail_n} + 待确认 {pd_n}")
                    b_bg, b_fg, b_bd = "#ECFDF5", "#047857", "#10B981"
                else:
                    banner_txt = ("✘ 账不平 · 任务判定失败：\n" + "\n".join("· " + p for p in (audit.get("problems") or [])))
                    b_bg, b_fg, b_bd = "#FEF2F2", "#B91C1C", "#EF4444"
                tk.Label(win, text=banner_txt, bg=b_bg, fg=b_fg, justify="left", wraplength=870,
                         highlightthickness=1, highlightbackground=b_bd, anchor="w",
                         font=uik.F(10, "bold"), padx=10, pady=6).pack(fill="x", padx=16, pady=(0, 8))
            cards = tk.Frame(win, bg="#FFFFFF")
            cards.pack(fill="x", padx=16, pady=(0, 8))
            for c in (0, 1):
                cards.grid_columnconfigure(c, weight=1, uniform="rescard")

            def _card(r, c, bg, border, head_t, fg, n, pcs, wt):
                f = tk.Frame(cards, bg=bg, highlightthickness=2, highlightbackground=border)
                f.grid(row=r, column=c, sticky="nsew", padx=(0, 6) if c == 0 else (6, 0), pady=4)
                tk.Label(f, text=head_t, bg=bg, fg=fg, font=uik.F(11, "bold")).pack(anchor="w", padx=12, pady=(8, 0))
                tk.Label(f, text=f"{n} 条 / {pcs:.2f} 件 / {wt:.2f} kg", bg=bg, fg=fg,
                         font=("Microsoft YaHei UI", 15, "bold")).pack(anchor="w", padx=12, pady=(0, 8))
            _card(0, 0, "#ECFDF5", "#10B981", "✔ 本次新增（POC 已回读确认）", "#047857", ok_n, ok_p, ok_w)
            _card(0, 1, "#EFF6FF", "#3B82F6", "● 已录（含历史已存在）", "#1D4ED8", ex_n, ex_p, ex_w)
            _card(1, 0, "#FEF2F2", "#EF4444", "✘ 失败", "#B91C1C", fail_n, fail_p, fail_w)
            _card(1, 1, "#FFFBEB", "#F59E0B", "！待确认（不自动重录）", "#B45309", pd_n, pd_p, pd_w)
            if audit is not None:
                tk.Label(win, text=f"申报合计：{tot['count']} 条 / {tot['pieces']:.2f} 件 / {tot['weight']:.2f} kg"
                                   f"　POC 实际新增/追加单号 {len(audit.get('actual_new_docs') or [])} 张 / 成功单号 {len(audit.get('success_docs') or [])} 张",
                         bg="#F8FAFC", fg=uik.TEXT, font=uik.F(9), anchor="w", padx=10, pady=4).pack(fill="x", padx=16, pady=(0, 6))
            tk.Label(win, text="失败 / 待确认条目及差异行：", bg="#FFFFFF", fg=uik.TEXT,
                     font=uik.F(11, "bold")).pack(anchor="w", padx=16)
            box = tk.Frame(win, bg="#FFFFFF")
            box.pack(fill="both", expand=True, padx=16, pady=(4, 8))
            txt = tk.Text(box, height=10, wrap="word", font=uik.F(9), bg="#FFF7F7",
                          fg="#7F1D1D", relief="flat", highlightthickness=1, highlightbackground="#FCA5A5")
            sc = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
            txt.configure(yscrollcommand=sc.set)
            txt.pack(side="left", fill="both", expand=True)
            sc.pack(side="right", fill="y")
            if not fail_items and not (audit and audit.get("diff_rows")):
                txt.insert("end", "无失败/待确认/差异条目。\n")
            for i, it in enumerate(fail_items, 1):
                txt.insert("end", f"{i}. 行{it['line']} · {it['batch']}（{it['grade']}）· {it['state']} · "
                                  f"{float(it['pieces'] or 0):g} 件 / {float(it['weight'] or 0):g} kg\n")
                if it.get("step") or it.get("page_title") or it.get("category"):
                    txt.insert("end", f"   失败步骤：{it.get('step') or '—'}｜实际页面标题：{it.get('page_title') or '空'}"
                                      f"｜实际分类：{it.get('category') or '空'}\n")
                txt.insert("end", f"   原因：{it.get('reason') or '未填写'}\n")
                if it.get("screenshot"):
                    txt.insert("end", f"   截图：{it['screenshot']}\n")
                txt.insert("end", "\n")
            if audit and audit.get("diff_rows"):
                txt.insert("end", "—— 对账差异行 ——\n")
                for x in audit["diff_rows"]:
                    txt.insert("end", f"· {_ra.describe_row(x)}｜分类={x.get('run_category') or '未定'}"
                                      f"｜原因={x.get('failure_reason') or '—'}\n")
            txt.configure(state="disabled")
            btns = tk.Frame(win, bg="#FFFFFF")
            btns.pack(fill="x", padx=16, pady=(0, 14))

            def _do_retry():
                try:
                    win.destroy()
                except Exception:
                    pass
                self._retry_failed_entries(retry_rows, key, title, date)
            if retry_rows:
                rb = uik.make_button(btns, f"只重跑失败条目（{len(retry_rows)} 条）", "primary", _do_retry)
                rb.pack(side="left")
            uik.make_button(btns, "关闭", "secondary.Outline", win.destroy).pack(side="right")
        except Exception as e:
            self._log(f"[结果弹窗] 打开失败：{type(e).__name__}: {e}")

    def _retry_failed_entries(self, rows, key, title, date=""):
        """结束报告一键补录：只重跑失败/暂停条目；start_run 会先查台账、再查 POC 已录，已入的不重复开单。"""
        rows = [r for r in (rows or []) if r is not None]
        if not rows:
            messagebox.showinfo("提示", "没有失败条目需要重跑。")
            return
        self._log(f"[只重跑失败条目] 准备重跑 {len(rows)} 条（{title} {date}）：先查重，已入的不重复开单")
        # 若当前录入类型与失败任务不一致，自动切回对应类型
        try:
            want_title = title
            if want_title not in RECORD_TYPES:
                for _t, (_k, _kinds) in RECORD_TYPES.items():
                    if _k == key:
                        want_title = _t
                        break
            if want_title in RECORD_TYPES and self.record_dir.get() != want_title:
                self.record_dir.set(want_title)
        except Exception:
            pass
        self._pending_retry_rows = list(rows)
        self._auto_retry_confirm = True
        self.start_run()

    # ---------- 采购入库 ----------
    def _run_inbound(self, groups, no_sup, date=""):
        runner = None
        client = None
        _wd = None
        if not getattr(self, "_in_mixed_sub", False):
            self._begin_run_tracking("采购入库")
        try:
            from poc_outbound import PocInboundClient, ANCHORS, ListPageNotReadyError
            from poc_inbound_v2 import InboundV2
            date = date or self._target_date()
            rt = dict(self.cfg["runtime"])
            _pv, _save_rt, _approve_rt = self._effective_run_flags()
            rt["dry_run"] = False
            rt["preview_mode"] = _pv
            rt["shot_key_only"] = True
            rt["save_document"] = _save_rt
            rt["approve_document"] = _approve_rt
            if _pv:
                rt["step_delay_ms"] = min(int(rt.get("step_delay_ms", 180) or 180), 40)
                rt["action_delay_ms"] = min(int(rt.get("action_delay_ms", 300) or 300), 60)
            client = PocInboundClient(rt, ANCHORS, full_cfg=self.cfg)
            client.attach()
            client.page_log = self._log
            _wd = self._start_client_watchdog(client)
            self._log("已连接 POC：采购入库 v2（按字段名录入 → 逐格回读 → 保存前强校验）")
            # 勾选自动比对时：随后的读取前同步会重新打开并校验列表/日期（且最后停在采购入库列表），
            # 这里不再先打开一次，避免比对前反复关开/最大化窗口。
            if not self.match_var.get():
                try:
                    client.ensure_list_page("原料采购入库列表", timeout=15.0, retries=3,
                                            allow_reuse=True, log=self._log, raise_on_fail=True)
                except ListPageNotReadyError as e:
                    self._log(f"[入库列表页未就绪] {e}；已中止本次方向任务，不录入任何单据")
                    self._ui(lambda m=str(e): messagebox.showwarning("入库列表页未就绪，已中止本次方向任务", m))
                    return
            if not self._preflight(client, ["原料采购入库列表"], date,
                                   skip_date=bool(self.match_var.get())):
                self._log("[复位失败] 残留单据未处理或列表日期没对齐，本次不录入，请处理后重试")
                return
            try:
                _ls = client._find_mdi_child("原料采购入库列表") or client.main
                client.ensure_control_memory("inbound_purchase_list", _ls)
            except Exception as e:
                self._log(f"[控件记忆] 采购入库列表页扫描跳过：{e}")
            _fresh_ok = (getattr(self, "_run_fresh_date", "") == date
                         and getattr(self, "_run_fresh_key", "") in ("inbound_purchase", "inbound_mixed")
                         and getattr(self, "poc_read_ok", False))
            if self.match_var.get() and not _fresh_ok:
                self._refresh_poc_details_for(date, keep_list="原料采购入库列表")
            if not getattr(self, "poc_read_ok", False):
                if getattr(self, "poc_list_not_open", False):
                    self._log("[列表未打开] POC 列表页未打开，本次不建单（不熔断；把 POC 窗口置前后点『重连 POC』再试）")
                    return
                self._log("[熔断] POC 未连通，本次不建单")
                self._ui(lambda: self._set_poc_fence(False))
                return

            # 当场去重：台账 + 刚读到的 POC 明细
            _all_in_rows = [r for v in (groups or {}).values() for r in v] + list(no_sup or [])
            groups = {k: self._dedupe_against_poc(v, date) for k, v in (groups or {}).items()}
            groups = {k: v for k, v in groups.items() if v}
            no_sup = self._dedupe_against_poc(no_sup, date)
            self._mark_dedupe_rows_done(_all_in_rows)
            if not groups and not no_sup:
                self._log("所有采购行在 POC/台账里都已存在，本次 0 新建")
                return

            runner = InboundV2(client, self.cfg, self._log)
            runner.fail_shot_hook = self._failure_shot
            self._stage_runner_inbound = runner
            counts, total = runner.run(groups, no_sup,
                                       save=_save_rt,
                                       approve=_approve_rt,
                                       doc_date=date,
                                       existing_docs=self._poc_docs_for_merge("purchase"))
            stopped_ac = bool(getattr(runner, "stopped_after_current", False))
            self._collect_manual_weight(runner, "采购入库")
            if _pv:
                self._log(runner.preview_report or "（预演无报告）")
                self._log(f"采购入库预演结束：预演通过 {counts.get('预演通过', 0)}、预演不通过 {counts.get('预演不通过', 0)}、"
                          f"跳过 {counts.get('跳过', 0)}、失败 {counts.get('失败', 0)}，共 {total} 行（未保存、未审核、未生成单号）")
                self._preview_popup(runner.preview_ok, runner.preview_report,
                                    getattr(runner, "preview_report_path", ""),
                                    "采购入库 · 预演比对报告")
                return
            self._mark_rows_from_outcomes(runner)
            blocked = bool(getattr(runner, "preflight_result", None)
                           and not runner.preflight_result.get("ok"))
            if blocked:
                self._log(f"采购入库已暂停：建档预检失败 {len(runner.preflight_result.get('failures') or [])} 个批号，"
                          "未开单；请先确认失败清单，再点『只重跑失败条目』")
                if not getattr(self, "_in_mixed_sub", False):
                    self._finish_inbound_run_and_report([runner], getattr(self, "_last_run_key", "inbound_purchase"),
                                                         getattr(self, "_last_run_title", "采购入库"), date)
                return "blocked"
            self._log(f"采购入库结束：成功 {counts['成功']}、草稿 {counts['已存草稿']}、"
                      f"跳过 {counts['跳过']}、失败 {counts['失败']}、建档失败 {counts.get('建档失败', 0)}，共 {total} 行（与清单行数一致）")
            self._log(f"录入日期={date} 的单据 {len(runner.docnos)} 张：{'、'.join(runner.docnos) or '无'}")
            if not getattr(self, "_in_mixed_sub", False):
                self._notify_manual_weight_reminders()
                self._finish_inbound_run_and_report([runner], getattr(self, "_last_run_key", "inbound_purchase"),
                                                     getattr(self, "_last_run_title", "采购入库"), date)
            if stopped_ac:
                self._log("[本单录完后停止] 采购入库已按要求停止后续开单；剩余未录条目保留待执行，可断点续跑")
                return "after_current"
        except ListPageNotReadyError as e:
            self._log(f"[采购入库已中止] 入库列表页未就绪：{e}；本次方向任务不继续，不保存任何单据")
            self._ui(lambda m=str(e): messagebox.showwarning("入库列表页未就绪，已中止本次方向任务", m))
        except StopTaskError as e:
            self._handle_stop(e, runner, client, "采购入库")
            return "stopped"
        except Exception as e:
            import traceback
            _pc = getattr(self._resume_mod, "PocPauseError", None) if self._resume_mod is not None else None
            if _pc is not None and isinstance(e, _pc):
                self._log(f"[采购入库已暂停] {e.reason}；进度已保存，未完成条目保持待执行，重启后可续跑。")
                self._ui(lambda m=e.reason: messagebox.showwarning("已暂停，进度已保存", f"POC 异常，已暂停：{m}\n进度已保存，重启后可续跑。"))
                return
            self._log(f"录入出错: {type(e).__name__}: {e!r}\n{traceback.format_exc()}")
            self._failure_shot("批量", f"采购入库异常：{type(e).__name__}: {e}")
            self._ui(lambda: messagebox.showerror("错误", f"录入出错:\n{type(e).__name__}: {e!r}"))
        finally:
            self._stop_client_watchdog(_wd)
            self.root.after(0, lambda: self.run_btn.configure(state="normal"))

    def _apply_inbound_readback(self, runner, rr):
        """把回读到的 POC 实际件数/重量灌进「报表 vs POC 合计核对」表。"""
        self.poc_read_error = getattr(runner, "readback_error", "") or ""
        rows = []
        for x in rr:
            if x.get("pieces") is None or x.get("weight") is None:
                continue
            rows.append({"kind": "purchase",
                         "batch": x.get("batch") or "",
                         "grade": x.get("grade") or "",
                         "doc_no": x.get("doc_no") or "",
                         "pieces": float(x.get("pieces") or 0),
                         "weight": float(x.get("weight") or 0)})
        self.poc_details = [r for r in getattr(self, "poc_details", []) if r.get("kind") != "purchase"] + rows
        self.reconcile()

    def _apply_transfer_readback_rows(self, rr):
        """把 v2 回读到的调拨明细件数/重量灌进「报表 vs POC 合计核对」的调拨入库行。"""
        rows = []
        for x in rr or []:
            if x.get("pieces") is None or x.get("weight") is None:
                continue
            rows.append({"kind": "transfer",
                         "batch": x.get("batch") or "",
                         "grade": x.get("grade") or "",
                         "doc_no": x.get("doc_no") or "",
                         "pieces": float(x.get("pieces") or 0),
                         "weight": float(x.get("weight") or 0)})
        self.poc_details = [r for r in getattr(self, "poc_details", []) if r.get("kind") != "transfer"] + rows
        self.reconcile()

    def _apply_transfer_readback(self, audit):
        """把调拨单回读到的件数/重量灌进「报表 vs POC 合计核对」的调拨入库行。"""
        rows = []
        for d in (audit or {}).get("doc", []):
            if d.get("pieces") is None or d.get("weight") is None:
                continue
            rows.append({"kind": "transfer",
                         "batch": d.get("batch") or "",
                         "grade": d.get("grade") or "",
                         "doc_no": d.get("doc_no") or "",
                         "pieces": float(d.get("pieces") or 0),
                         "weight": float(d.get("weight") or 0)})
        self.poc_details = [r for r in getattr(self, "poc_details", []) if r.get("kind") != "transfer"] + rows
        self.reconcile()


    # ---------- 调拨入库（转入） ----------
    def _run_transfer(self, rows, date=""):
        """调拨入库 v2：按控件 AutomationId 填头部，按明细列名写件数/重量，逐格回读，
        保存前强校验（操作人/出库仓/目的仓/货位非空、件数>0、重量>0），保存审核后按单号回查。"""
        if not getattr(self, "_in_mixed_sub", False):
            self._begin_run_tracking("调拨入库")
        runner = None
        client = None
        _wd = None
        try:
            from poc_outbound import PocTransferClient, ANCHORS, ListPageNotReadyError
            from poc_transfer_v2 import TransferV2
            date = date or self._target_date()
            rt = dict(self.cfg["runtime"])
            _pv, _save_rt, _approve_rt = self._effective_run_flags()
            rt["dry_run"] = False
            rt["preview_mode"] = _pv
            rt["shot_key_only"] = True
            rt["save_document"] = _save_rt
            rt["approve_document"] = _approve_rt
            if _pv:
                rt["step_delay_ms"] = min(int(rt.get("step_delay_ms", 180) or 180), 40)
                rt["action_delay_ms"] = min(int(rt.get("action_delay_ms", 300) or 300), 60)
            client = PocTransferClient(rt, ANCHORS, full_cfg=self.cfg)
            client.attach()
            client.page_log = self._log
            _wd = self._start_client_watchdog(client)
            self._log("已连接 POC：调拨入库 v2（按控件名/列名录入 → 逐格回读 → 保存前强校验）")
            if not self.match_var.get():
                try:
                    client.ensure_list_page("原料其它入库列表", timeout=15.0, retries=3,
                                            allow_reuse=True, log=self._log, raise_on_fail=True)
                except ListPageNotReadyError as e:
                    self._log(f"[入库列表页未就绪] {e}；已中止本次方向任务，不录入任何单据")
                    self._ui(lambda m=str(e): messagebox.showwarning("入库列表页未就绪，已中止本次方向任务", m))
                    return
            if not self._preflight(client, ["原料其它入库列表"], date,
                                   skip_date=bool(self.match_var.get())):
                self._log("[复位失败] 残留单据未处理或列表日期没对齐，本次不录入，请处理后重试")
                return
            try:
                _ls = client._find_mdi_child("原料其它入库列表") or client.main
                client.ensure_control_memory("inbound_transfer_list", _ls)
            except Exception as e:
                self._log(f"[控件记忆] 调拨入库列表页扫描跳过：{e}")
            _fresh_ok = (getattr(self, "_run_fresh_date", "") == date
                         and getattr(self, "_run_fresh_key", "") == "inbound_transfer"
                         and getattr(self, "poc_read_ok", False))
            if self.match_var.get() and not _fresh_ok:
                self._refresh_poc_details_for(date, keep_list="原料其它入库列表")
            if not getattr(self, "poc_read_ok", False):
                if getattr(self, "poc_list_not_open", False):
                    self._log("[列表未打开] POC 列表页未打开，本次不建单（不熔断；把 POC 窗口置前后点『重连 POC』再试）")
                    return
                self._log("[熔断] POC 未连通，本次不建单")
                self._ui(lambda: self._set_poc_fence(False))
                return

            _all_tr_rows = list(rows or [])
            rows = self._dedupe_against_poc(rows, date)
            self._mark_dedupe_rows_done(_all_tr_rows)
            if not rows:
                self._log("所有调拨行在 POC/台账里都已存在，本次 0 新建")
                return

            runner = TransferV2(client, self.cfg, self._log)
            runner.fail_shot_hook = self._failure_shot
            self._stage_runner_transfer = runner
            counts, total = runner.run(rows,
                                       save=_save_rt,
                                       approve=_approve_rt,
                                       doc_date=date)
            stopped_ac = bool(getattr(runner, "stopped_after_current", False))
            self._collect_manual_weight(runner, "调拨入库")
            if _pv:
                self._log(runner.preview_report or "（预演无报告）")
                self._log(f"调拨入库预演结束：预演通过 {counts.get('预演通过', 0)}、预演不通过 {counts.get('预演不通过', 0)}、"
                          f"跳过 {counts.get('跳过', 0)}、失败 {counts.get('失败', 0)}，共 {total} 行（未保存、未审核、未生成单号）")
                self._preview_popup(runner.preview_ok, runner.preview_report,
                                    getattr(runner, "preview_report_path", ""),
                                    "调拨入库 · 预演比对报告")
                return
            self._mark_rows_from_outcomes(runner)
            blocked = bool(getattr(runner, "preflight_result", None)
                           and not runner.preflight_result.get("ok"))
            if blocked:
                self._log(f"调拨入库已暂停：建档预检失败 {len(runner.preflight_result.get('failures') or [])} 个批号，"
                          "未开单；请先确认失败清单，再点『只重跑失败条目』")
                if not getattr(self, "_in_mixed_sub", False):
                    self._finish_inbound_run_and_report([runner], getattr(self, "_last_run_key", "inbound_transfer"),
                                                         getattr(self, "_last_run_title", "调拨入库(转入)"), date)
                return "blocked"
            self._log(f"调拨入库结束：成功 {counts['成功']}、草稿 {counts['已存草稿']}、"
                      f"跳过 {counts['跳过']}、失败 {counts['失败']}、建档失败 {counts.get('建档失败', 0)}，共 {total} 行（与清单行数一致）")
            if not getattr(self, "_in_mixed_sub", False):
                self._notify_manual_weight_reminders()
                self._finish_inbound_run_and_report([runner], getattr(self, "_last_run_key", "inbound_transfer"),
                                                     getattr(self, "_last_run_title", "调拨入库(转入)"), date)
            self._log(f"录入日期={date} 的单据 {len(runner.docnos)} 张：{'、'.join(runner.docnos) or '无'}")
            if stopped_ac:
                self._log("[本单录完后停止] 调拨入库已按要求停止后续开单；剩余未录条目保留待执行，可断点续跑")
                return "after_current"
        except ListPageNotReadyError as e:
            self._log(f"[调拨入库已中止] 入库列表页未就绪：{e}；本次方向任务不继续，不保存任何单据")
            self._ui(lambda m=str(e): messagebox.showwarning("入库列表页未就绪，已中止本次方向任务", m))
        except StopTaskError as e:
            self._handle_stop(e, runner, client, "调拨入库")
            return "stopped"
        except Exception as e:
            import traceback
            _pc = getattr(self._resume_mod, "PocPauseError", None) if self._resume_mod is not None else None
            if _pc is not None and isinstance(e, _pc):
                self._log(f"[调拨入库已暂停] {e.reason}；进度已保存，未完成条目保持待执行，重启后可续跑。")
                self._ui(lambda m=e.reason: messagebox.showwarning("已暂停，进度已保存", f"POC 异常，已暂停：{m}\n进度已保存，重启后可续跑。"))
                return
            self._log(f"录入出错: {type(e).__name__}: {e!r}\n{traceback.format_exc()}")
            self._failure_shot("批量", f"调拨入库异常：{type(e).__name__}: {e}")
            self._ui(lambda: messagebox.showerror("错误", f"录入出错:\n{type(e).__name__}: {e!r}"))
        finally:
            self._stop_client_watchdog(_wd)
            self.root.after(0, lambda: self.run_btn.configure(state="normal"))

    def _outbound_max_rows(self) -> int:
        """单张出库单明细行数上限（可配置）：fixed_outbound.max_rows_per_doc 或 runtime.max_rows_per_doc。"""
        for src in (self.cfg.get("fixed_outbound") or {}, self.cfg.get("runtime") or {}, self.cfg):
            try:
                v = src.get("max_rows_per_doc")
                if v is not None and str(v).strip() != "":
                    iv = int(float(v))
                    if iv > 0:
                        return iv
            except Exception:
                continue
        return 30

    def _process_outbound_docs(self, client, rows, tag="领用出库", progress_cb=None):
        """领用出库统一流程：开单前查同方向已有单据防重（断点续跑）→ 按行数上限拆单 →
        每张开单并自动填表头 → 逐行录入（逐行回读）→ 保存前整单复核（行数/逐行/底部合计）→
        通过才保存/审核 → 记录单号/行数/合计/校验结果 + 每条任务状态原子落盘。
        返回 {"success": [items], "failed": [(item, reason)], "docs": [...], "existing": [...], "aborted": bool}。"""
        import traceback
        from poc_outbound import ListPageNotReadyError
        tp = getattr(self, "_run_progress", None)
        rows = list(rows)
        # 开单前查重：POC 同方向（领用出库列表）已有同批号单据 → 记为『已完成（已存在单号）』并跳过
        existing_items = []
        try:
            _ex_rows = client.list_existing_docs("out", refresh=False)
            _ex_map = {}
            for _r in _ex_rows or []:
                _ex_map.setdefault(_r.get("batch"), []).append(_r)
            if _ex_map:
                keep = []
                for it in rows:
                    b = client._norm_batch(it.get("batch_no"))
                    hits = _ex_map.get(b)
                    if hits:
                        d0 = hits[0]
                        dno0 = d0.get("doc_no") or ""
                        self._log(f"  [断点续跑·已有同方向单据] {it.get('batch_no')} 已有领用出库单 "
                                  f"{dno0 or '(无单号)'}（状态={d0.get('status')}），"
                                  f"记为『已完成（已存在单号）』并跳过，不重复开单")
                        existing_items.append(it)
                        if tp is not None:
                            try:
                                tid = it.get("_task_id")
                                if tid is not None:
                                    tp.mark_existing(tid, dno0)
                            except Exception:
                                pass
                        continue
                    keep.append(it)
                rows = keep
                if existing_items:
                    self._log(f"  [防重] 领用出库已有单据跳过 {len(existing_items)} 条，剩余 {len(rows)} 条待开单")
        except ListPageNotReadyError as e:
            self._log(f"  [出库列表页未就绪] {e}；已中止本次方向任务，不继续查重/开单")
            return {"success": [], "failed": [(it, str(e)) for it in rows], "docs": [],
                    "existing": existing_items, "aborted": True, "error": str(e)}
        except Exception as e:
            self._log(f"  [防重] 查询领用出库已有单据失败（继续，但不能保证无重复）: {type(e).__name__}: {e}")
        if not rows:
            return {"success": [], "failed": [], "docs": [], "existing": existing_items, "aborted": False}
        # 断点进度：续跑前清掉上一轮未保存草稿的『已录入待保存』标记（这些条目需重新录入），并打印跳过/待执行
        if tp is not None:
            try:
                _ids = [it.get("_task_id") for it in rows if it.get("_task_id") is not None]
                if _ids:
                    tp.clear_entered(_ids)
                _smx = tp.summary()
                self._log(f"[断点续跑] 跳过已完成 {_smx['done']} 条、本次待执行 {len(rows)} 条（共 {_smx['total']} 条）")
                self._refresh_progress_status(tp, prefix="出库进度")
            except Exception:
                pass
        max_rows = self._outbound_max_rows()
        if tp is not None:
            try:
                tp.set_step(f"准备开单：本次待执行 {len(rows)} 条", batch_no=rows[0].get("batch_no", ""))
                self._refresh_progress_status(tp, prefix="出库进度")
            except Exception:
                pass
        if max_rows <= 0 or max_rows >= len(rows):
            chunks = [list(rows)]
        else:
            chunks = [list(rows[i:i + max_rows]) for i in range(0, len(rows), max_rows)]
        if len(chunks) > 1:
            self._log(f"[拆单] {tag}共 {len(rows)} 条，超过单张上限 {max_rows} 条，自动拆成 {len(chunks)} 张单："
                      + "、".join(f"第{k}张{len(c)}条" for k, c in enumerate(chunks, 1)))
        else:
            self._log(f"[{tag}] 共 {len(rows)} 条，单张上限 {max_rows} 条，开 1 张单。")
        success, failed, docs = [], [], []
        preview_items, preview_failed, preview_reports = [], [], []
        _is_preview = bool(client.cfg.get("preview_mode") or getattr(client, "preview_mode", False))
        preview_bad_streak = 0
        _last_chunk_fail_sig = ""
        _chunk_fail_streak = 0
        idx_all = 0
        for ci, chunk in enumerate(chunks, 1):
            # 浮窗『本单录完后停止』：上一张单已完整录完 → 不再开下一张
            if self._consume_after_current_if_any():
                self._log(f"[本单录完后停止] {tag}上一张单已录完，按要求停止后续开单；"
                          f"剩余未录任务保留待执行（断点已保留，可续跑）")
                break
            part = f"{tag}单第{ci}/{len(chunks)}张" if len(chunks) > 1 else f"{tag}单"
            self._log(f"===== {part}：{len(chunk)} 条 =====")
            if tp is not None:
                try:
                    tp.set_step(f"开单并填写表头：{part}（{len(chunk)} 条）", batch_no=chunk[0].get("batch_no", ""))
                    self._refresh_progress_status(tp, prefix="出库进度")
                except Exception:
                    pass
            try:
                self._log("已连接 POC，导航到出库列表并开单…")
                client.open_new_outbound()
                if not getattr(client, "_outbound_doc_mem_scanned", False):
                    try:
                        client.ensure_control_memory("outbound_doc", client.ua.ControlFromHandle(client.doc_hwnd))
                    except Exception as me:
                        self._log(f"[控件记忆] 出库单据页扫描跳过：{me}")
                    client._outbound_doc_mem_scanned = True
                for w in getattr(client, "warnings", []):
                    self._log("  [需人工补] " + w)
                missing, values = client.validate_outbound_header()
                if missing:
                    # 缺字段显示「字段=空/当前值」；日期不一致等已是完整描述的条目原样显示，避免误写成「=空」
                    detail = "、".join(
                        (f"{m}={values.get(m, '') or '空'}" if m in values else str(m))
                        for m in missing)
                    raise RuntimeError(f"出库单表头必填项不完整：{detail}；已禁止保存")
                self._log("  [表头] " + "，".join(f"{k}={v}" for k, v in values.items() if k != "日期" and v)
                          + f"，日期={values.get('日期', client.doc_date)} 校验通过 ✔")
                ok_items = []
                for i, item in enumerate(chunk, 1):
                    idx_all += 1
                    _step_txt = (f"录入第 {i}/{len(chunk)} 条（总计第 {idx_all}/{len(rows)} 条）："
                                 f"{item['batch_no']}")
                    if tp is not None:
                        try:
                            tp.set_step(_step_txt, batch_no=item.get("batch_no", ""))
                            self._refresh_progress_status(tp, prefix="出库进度")
                        except Exception:
                            pass
                    self._log(f"录入第 {i}/{len(chunk)} 条（第 {idx_all}/{len(rows)} 条）："
                              f"{item['batch_no']} {item['pieces']} 件 / {item.get('weight')} kg")
                    if progress_cb:
                        try:
                            progress_cb(idx_all, len(rows), item)
                        except Exception:
                            pass
                    client.enter_one(item, i)
                    ok_items.append(item)
                    # 该行已录入并逐格回读确认：立即原子写入断点（阶段=已录入待保存 + 已完成计数/下一步）
                    if tp is not None:
                        try:
                            tid = item.get("_task_id")
                            if tid is not None:
                                tp.mark_entered(tid, step=f"已录入第 {idx_all}/{len(rows)} 条（待保存）：{item['batch_no']}")
                            self._log(f"[出库进度] {tp.progress_line()}")
                            self._refresh_progress_status(tp, prefix="出库进度")
                        except Exception:
                            pass
            except ListPageNotReadyError as e:
                # 列表页掉线/未就绪：立即中止本次方向全部剩余任务，不带未打开页面继续跑
                self._log(f"[{part} 已中止] {e}；后续单据不再执行")
                _last_reason = str(e)
                for it in chunk:
                    if it not in success and all(it is not x[0] for x in failed):
                        failed.append((it, _last_reason))
                        if tp is not None:
                            try:
                                tid = it.get("_task_id")
                                if tid is not None:
                                    tp.mark_failed(tid, _last_reason)
                            except Exception:
                                pass
                return {"success": success, "failed": failed, "docs": docs,
                        "existing": existing_items, "aborted": True, "error": _last_reason}
            except Exception as e:
                tb = traceback.format_exc()
                _pc = getattr(self._resume_mod, "PocPauseError", None) if self._resume_mod is not None else None
                if _pc is not None and isinstance(e, _pc):
                    # POC 卡死/进程消失：立即暂停，不硬点；本张未保存的条目保持『待执行』
                    self._log(f"[{part} 已暂停] {e.reason}；本张 {len(chunk)} 条保持待执行，进度已保存")
                    raise
                self._log(f"[{part} 失败] {type(e).__name__}: {e}\n{tb}")
                reason = f"{type(e).__name__}: {e}"
                _shot = self._failure_shot(chunk[0].get("batch_no", "") if chunk else "", f"{part}失败：{reason}")
                if _shot:
                    reason_disp = reason + f"｜截图={os.path.basename(_shot)}"
                else:
                    reason_disp = reason
                for it in chunk:
                    if it not in success and all(it is not x[0] for x in failed):
                        failed.append((it, reason_disp))
                        if tp is not None:
                            try:
                                tid = it.get("_task_id")
                                if tid is not None:
                                    tp.mark_failed(tid, reason_disp)
                            except Exception:
                                pass
                try:
                    client.close_doc()
                except Exception:
                    pass
                _sig = re.sub(r"\b[A-Za-z]*\d[\w.\-]*\b", "<ID>", reason)
                _sig = re.sub(r"\b\d+(?:\.\d+)?\b", "#", _sig).strip()[:180]
                if _sig == _last_chunk_fail_sig:
                    _chunk_fail_streak += 1
                else:
                    _last_chunk_fail_sig = _sig
                    _chunk_fail_streak = 1
                if _chunk_fail_streak >= 2:
                    _stop_reason = f"同一原因连续失败2次，已止损中止本次出库任务：{reason}"
                    self._log(f"[{part} 止损] {_stop_reason}")
                    for rem in chunks[ci:]:
                        for it in rem:
                            if it not in success and all(it is not x[0] for x in failed):
                                failed.append((it, _stop_reason))
                                if tp is not None:
                                    try:
                                        tid = it.get("_task_id")
                                        if tid is not None:
                                            tp.mark_failed(tid, _stop_reason)
                                    except Exception:
                                        pass
                    return {"success": success, "failed": failed, "docs": docs,
                            "existing": existing_items, "aborted": True, "error": _stop_reason}
                continue

            # 保存前整单复核：滚回顶部逐屏回读全部行 + 底部合计
            try:
                rev = client.review_outbound_doc(ok_items, log=self._log)
            except Exception as e:
                tb = traceback.format_exc()
                self._log(f"[{part} 整单复核异常] {type(e).__name__}: {e}\n{tb}")
                rev = {"ok": False, "problems": [f"整单复核异常：{type(e).__name__}: {e}"],
                       "doc_sum": (0.0, 0.0), "footer": (None, None)}
            if not rev.get("ok"):
                probs = rev.get("problems") or ["未知差异"]
                self._log(f"[{part} 整单复核未通过] 已禁止保存和审核，差异 {len(probs)} 项：")
                for p in probs:
                    self._log(f"  [禁止保存] {p}")
                _pp = list(probs)
                self._ui(lambda pp=_pp: messagebox.showerror(
                    "整单复核未通过，已禁止保存",
                    f"{tag}单整单复核未通过，已禁止保存和审核。\n差异明细（共 {len(pp)} 项）：\n"
                    + "\n".join(f"· {x}" for x in pp[:20]) + ("\n……其余见日志" if len(pp) > 20 else "")))
                _shot_r = self._failure_shot(ok_items[0].get("batch_no", "") if ok_items else "", f"{part}整单复核未通过")
                for it in ok_items:
                    failed.append((it, "整单复核未通过，已禁止保存：" + "；".join(probs[:3])
                                   + (f"｜截图={os.path.basename(_shot_r)}" if _shot_r else "")))
                    if tp is not None:
                        try:
                            tid = it.get("_task_id")
                            if tid is not None:
                                tp.mark_failed(tid, "整单复核未通过：" + "；".join(probs[:3]))
                        except Exception:
                            pass
                try:
                    client.close_doc()
                except Exception:
                    pass
                return {"success": success, "failed": failed, "docs": docs,
                        "existing": existing_items, "aborted": True}

            dpcs, dwt = rev.get("doc_sum", (0.0, 0.0))
            ftr = rev.get("footer", (None, None))
            _chunk_fail_streak = 0
            _last_chunk_fail_sig = ""
            self._log(f"[整单复核通过] {part} 行数={len(ok_items)} 合计={dpcs}件/{dwt}kg "
                      f"底部合计OCR={ftr[0]}件/{ftr[1]}kg 逐行回读全部一致 ✔")
            if _is_preview:
                # 预演模式：停在保存前，不点保存/审核、不生成单号；输出逐行+总计报告后放弃关闭
                rep = self._build_outbound_preview_report(ok_items, rev, part)
                path = self._save_preview_text(part, rep["text"])
                self._log(rep["text"])
                if path:
                    self._log(f"  预演比对报告已保存：{path}")
                preview_reports.append({"ok": rep["ok"], "text": rep["text"], "path": path})
                if rep["ok"]:
                    preview_items.extend(ok_items)
                    preview_bad_streak = 0
                else:
                    preview_bad_streak += 1
                    _shot_p = self._failure_shot(
                        ok_items[0].get("batch_no", "") if ok_items else "", f"{part}预演比对不一致")
                    for it in ok_items:
                        preview_failed.append((it, "预演比对存在不一致（未保存）"
                                               + (f"｜截图={os.path.basename(_shot_p)}" if _shot_p else "")))
                try:
                    if hasattr(client, "discard_doc"):
                        client.discard_doc()
                    else:
                        client.close_doc()
                except Exception as e:
                    self._log(f"  [预演] 放弃关闭未保存单据失败：{e}")
                if preview_bad_streak >= 2:
                    _reason = "预演比对连续2张单不一致，已止损中止"
                    for rem in chunks[ci:]:
                        for it in rem:
                            if it not in preview_items and all(it is not x[0] for x in preview_failed):
                                preview_failed.append((it, _reason))
                    self._log(f"[{part} 预演止损] {_reason}")
                    return {"success": success, "failed": failed, "docs": docs,
                            "existing": existing_items, "aborted": True, "error": _reason,
                            "preview": True, "preview_items": preview_items,
                            "preview_failed": preview_failed, "preview_reports": preview_reports,
                            "preview_ok": False}
                continue
            if tp is not None:
                try:
                    tp.set_step(f"{part} 整单复核通过（{len(ok_items)} 行/{dpcs}件/{dwt}kg），准备保存",
                                batch_no=ok_items[0].get("batch_no", "") if ok_items else "")
                    self._refresh_progress_status(tp, prefix="出库进度")
                except Exception:
                    pass
            try:
                client.save()
            except Exception as e:
                tb = traceback.format_exc()
                self._log(f"[{part} 保存被拦截/失败] {type(e).__name__}: {e}\n{tb}")
                _ee = f"{type(e).__name__}: {e}"
                self._ui(lambda msg=_ee: messagebox.showerror("保存被拦截", f"{tag}单保存失败，未保存：\n{msg}"))
                _shot_s = self._failure_shot(ok_items[0].get("batch_no", "") if ok_items else "", f"{part}保存失败")
                for it in ok_items:
                    failed.append((it, f"保存失败：{e}" + (f"｜截图={os.path.basename(_shot_s)}" if _shot_s else "")))
                    if tp is not None:
                        try:
                            tid = it.get("_task_id")
                            if tid is not None:
                                tp.mark_failed(tid, f"保存失败：{e}")
                        except Exception:
                            pass
                try:
                    client.close_doc()
                except Exception:
                    pass
                return {"success": success, "failed": failed, "docs": docs,
                        "existing": existing_items, "aborted": True}
            doc_no = ""
            try:
                doc_no = client.read_doc_no() or ""
            except Exception:
                doc_no = ""
            self._log(f"[整单汇总] {part} 单号={doc_no or '(未读到)'} 行数={len(ok_items)} "
                      f"合计={dpcs}件/{dwt}kg 逐行回读校验=通过"
                      + (f"（拆单第{ci}/{len(chunks)}张）" if len(chunks) > 1 else "")
                      + ("（未勾保存草稿，仅停留草稿）" if not client.cfg["save_document"] else ""))
            # 保存成功并回读单号后：立即逐条把状态/已完成条数/单号/当前步骤原子写入断点（不等审核）
            if tp is not None:
                try:
                    for it in ok_items:
                        tid = it.get("_task_id")
                        if tid is not None:
                            tp.mark_done(tid, doc_no=doc_no or "", note="已保存单据，待审核/已完成")
                    tp.set_step(f"{part} 已保存并回读单号={doc_no or '(未读到)'}（{len(ok_items)} 行/{dpcs}件/{dwt}kg）",
                                batch_no=ok_items[0].get("batch_no", "") if ok_items else "", doc_no=doc_no or "")
                    self._log(f"[出库进度] {tp.progress_line()}")
                    self._refresh_progress_status(tp, prefix="出库进度")
                except Exception:
                    pass
            if tp is not None:
                try:
                    tp.set_step(f"{part} 审核单据：{doc_no or '(未读到)'}", doc_no=doc_no or "")
                except Exception:
                    pass
            try:
                client.approve()
                if client.cfg.get("approve_document"):
                    self._log(f"  [审核] {part} 单号={doc_no or '(未读到)'} 已审核")
            except Exception as e:
                tb = traceback.format_exc()
                self._log(f"[{part} 审核失败] {type(e).__name__}: {e}\n{tb}")
                _shot_a = self._failure_shot(ok_items[0].get("batch_no", "") if ok_items else "", f"{part}审核失败")
                for it in ok_items:
                    failed.append((it, f"已保存草稿（单号 {doc_no or '未知'}）但审核失败：{e}"
                                   + (f"｜截图={os.path.basename(_shot_a)}" if _shot_a else "")))
                    # 已保存草稿有单号：进度标已完成并注明审核失败，避免断点续跑重复开单
                    if tp is not None:
                        try:
                            tid = it.get("_task_id")
                            if tid is not None:
                                tp.mark_done(tid, doc_no=doc_no or "",
                                             note=f"已保存草稿，审核失败：{e}")
                        except Exception:
                            pass
                try:
                    client.close_doc()
                except Exception:
                    pass
                continue
            docs.append({"doc_no": doc_no, "rows": len(ok_items), "pieces": dpcs, "weight": dwt,
                         "part": part, "items": list(ok_items)})
            for it in ok_items:
                if tp is not None:
                    try:
                        tid = it.get("_task_id")
                        if tid is not None:
                            tp.mark_done(tid, doc_no=doc_no or "")
                    except Exception:
                        pass
            if tp is not None:
                try:
                    self._log(f"[出库进度] {tp.progress_line()}")
                    self._refresh_progress_status(tp, prefix="出库进度")
                except Exception:
                    pass
            success.extend(ok_items)
            try:
                client.close_doc()
            except Exception:
                pass
        if _is_preview:
            return {"success": success, "failed": failed, "docs": docs,
                    "existing": existing_items, "aborted": False, "preview": True,
                    "preview_items": preview_items, "preview_failed": preview_failed,
                    "preview_reports": preview_reports,
                    "preview_ok": bool(preview_items) and not preview_failed}
        return {"success": success, "failed": failed, "docs": docs,
                "existing": existing_items, "aborted": False}

    def _run_outbound(self, rows):
        self._begin_run_tracking("领用出库")
        _pv, _save_rt, _approve_rt = self._effective_run_flags()
        if _pv:
            self._run_progress = None
        # 续跑沿用断点任务里的业务日期（重启后助手页签可能已变，不能跟着变）
        _resume_date = str(getattr(self, "_resume_task_date", "") or "").strip()
        _cur_sheet_date = ""
        try:
            _cur_sheet_date = self._target_date()
        except Exception:
            pass
        _biz_date = _resume_date or _cur_sheet_date
        if _resume_date:
            self._log(f"[断点续跑] 业务日期沿用断点任务日期={_resume_date}"
                      + (f"（助手当前页签={_cur_sheet_date}）" if _cur_sheet_date and _cur_sheet_date != _resume_date else ""))
        # 断点续跑：若调用方未预设进度（例如直接调用），先按条拆任务落盘
        if getattr(self, "_run_progress", None) is None or not getattr(self._run_progress, "data", None):
            try:
                if self._resume_mod is not None and not _pv:
                    tp = self._resume_mod.TaskProgress()
                    date = _biz_date
                    wh = self._task_warehouse()
                    tp.create_run("outbound", "领用出库", rows, action="领用出库",
                                  warehouse=wh, date=date,
                                  extra={"save": bool(_save_rt)})
                    for task, orig in zip(tp.data["tasks"], rows):
                        orig["_task_id"] = task["id"]
                        task["item"]["_task_id"] = task["id"]
                    self._run_progress = tp
                    self._log(f"[断点续跑] 已把本次领用出库拆成 {tp.summary()['total']} 条独立任务写入进度文件：{tp.path}")
            except Exception as e:
                self._log(f"[断点续跑] 写入进度文件失败（不影响本次执行）: {type(e).__name__}: {e}")
                self._run_progress = None
        tp = None if _pv else getattr(self, "_run_progress", None)
        client = None
        _wd = None
        try:
            from poc_outbound import PocClient, ANCHORS, ListPageNotReadyError
            rt = dict(self.cfg["runtime"])
            rt["dry_run"] = False
            rt["preview_mode"] = _pv
            rt["shot_key_only"] = True
            rt["save_document"] = _save_rt
            rt["approve_document"] = _approve_rt
            if _pv:
                rt["step_delay_ms"] = min(int(rt.get("step_delay_ms", 180) or 180), 40)
                rt["action_delay_ms"] = min(int(rt.get("action_delay_ms", 300) or 300), 60)
            client = PocClient(rt, ANCHORS, full_cfg=self.cfg)
            client.attach()
            client.page_log = self._log
            try:
                client.doc_date = _biz_date or self._target_date()
            except Exception:
                pass
            # 看门狗：分级探测 + 忙碌等待自动恢复（不再一超时就暂停）
            _wd = self._start_client_watchdog(client)
            if tp is not None:
                _sm0 = tp.summary()
                if _sm0.get("done") or _sm0.get("entered"):
                    self._log(f"[断点续跑] 跳过已完成 {_sm0['done']} 条、本次待执行 {len(rows)} 条"
                              + (f"（另有已录入待保存 {_sm0['entered']} 条，未保存草稿需重新录入）"
                                 if _sm0.get("entered") else ""))
                self._refresh_progress_status(tp, prefix="出库进度")
            # 开单前强制页面就绪：顶部入口按下/选中 + 状态栏 OCR 出现“操作模块:列表名” + 列表加载完成（行数稳定、查询结束）；
            # 超时自动重开重试 3 次，仍失败明确提示“出库列表页未就绪”并中止本次方向全部任务
            _list_name = str(self.cfg.get("list_window_name") or "原料领用出库列表")
            _want_sync_date = bool(self.cfg.get("auto_sync_poc_date", True))
            if _want_sync_date:
                self._log(f"[日期同步] 手动开始录入：打开『{_list_name}』并先按助手业务日期 {_biz_date} 对齐查询日期"
                          f"（不使用系统当天日期）…")
            else:
                self._log("[日期同步] 『读取前自动同步 POC 日期』未勾选：保持 POC 当前查询日期，不用系统日期覆盖")
            try:
                _pinfo = client.ensure_list_page(_list_name, timeout=15.0, retries=3,
                                                 allow_reuse=True, log=self._log, raise_on_fail=True,
                                                 sync_date=(_biz_date if _want_sync_date else ""))
                if _pinfo.get("ok"):
                    self._page_not_ready_dirs.pop("outbound", None)
                try:
                    _ls = client._find_mdi_child(_list_name) or client.main
                    client.ensure_control_memory("outbound_list", _ls)
                except Exception as e:
                    self._log(f"[控件记忆] 出库列表页扫描跳过：{e}")
            except ListPageNotReadyError as e:
                if (getattr(e, "info", None) or {}).get("date_sync_failed"):
                    self._log(f"[出库已中止] {e}；未修改/录入任何单据")
                    self._ui(lambda m=str(e): messagebox.showerror("POC 日期切换失败", m))
                else:
                    self._log(f"[出库列表页未就绪] {e}；已中止本次方向任务，不保存任何单据")
                    self._ui(lambda m=str(e): messagebox.showwarning("出库列表页未就绪，已中止本次方向任务", m))
                return
            res = self._process_outbound_docs(client, rows, tag="领用出库")
            if res.get("preview"):
                _txt = "\n\n".join(str(x.get("text") or "") for x in res.get("preview_reports") or [])
                _path = self._save_preview_text("出库预演汇总", _txt) if _txt else ""
                self._log(f"领用出库预演结束：预演通过 {len(res.get('preview_items') or [])} 条，"
                          f"预演不通过 {len(res.get('preview_failed') or [])} 条"
                          f"（未保存、未审核、未生成单号）")
                if _path:
                    self._log(f"  出库预演汇总比对报告：{_path}")
                self._preview_popup(bool(res.get("preview_ok")), _txt, _path,
                                    "领用出库 · 预演比对报告")
                return
            ok_n = len(res["success"])
            fail_n = len(res["failed"])
            ex_n = len(res.get("existing") or [])
            try:
                self._float_accumulate_outbound(res)
            except Exception:
                pass
            self._log(f"出库流程结束：成功 {ok_n} 条，失败 {fail_n} 条，"
                      + (f"已完成（已存在单号）跳过 {ex_n} 条，" if ex_n else "")
                      + f"共保存 {len(res['docs'])} 张单："
                      + "、".join(f"{d['doc_no'] or '(无单号)'}({d['rows']}行/{d['pieces']}件/{d['weight']}kg)"
                                 for d in res["docs"]))
            if res["failed"]:
                msg = "\n".join(f"· {it.get('batch_no')}：{r}" for it, r in res["failed"][:20])
                self._ui(lambda: messagebox.showwarning(
                    "领用出库部分失败",
                    f"成功 {ok_n} 条，失败 {fail_n} 条。\n失败明细：\n{msg}"))
        except ListPageNotReadyError as e:
            self._log(f"[出库已中止] {e}；本次方向任务不再继续，不保存任何单据")
            self._ui(lambda m=str(e): messagebox.showwarning("出库列表页未就绪，已中止本次方向任务", m))
        except StopTaskError as e:
            self._handle_stop(e, None, client, "领用出库")
        except Exception as e:
            _pc = getattr(self._resume_mod, "PocPauseError", None) if self._resume_mod is not None else None
            if _pc is not None and isinstance(e, _pc):
                rep = self._pause_report(tp, e, "出库", fallback_rows=len(rows), wd=_wd)
                msgp = rep["msg"]
                self._ui(lambda m=msgp: messagebox.showwarning("已暂停，进度已保存", m))
            else:
                self._log(f"录入出错: {e}")
                self._failure_shot("批量", f"领用出库异常：{type(e).__name__}: {e}")
                self._ui(lambda: messagebox.showerror("错误", f"录入出错:\n{e}"))
        finally:
            try:
                if _wd is not None:
                    _wd.stop()
                self._run_watchdog = None
            except Exception:
                pass
            try:
                self._resume_task_date = ""
            except Exception:
                pass
            self.root.after(0, lambda: self.run_btn.configure(state="normal"))

    # ---------- 日志 ----------
    def _log(self, msg: str):
        """线程安全写日志：界面文本框 + 本地文件永久保存（按天分片）+ 本次运行缓冲（导出错误用）。"""
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        line = f"{ts} {msg}\n"
        # 本次运行片段缓冲（导出本次错误 zip 用）
        try:
            with self._run_ctx_lock:
                self._run_log_lines.append(line)
                if len(self._run_log_lines) > 5000:
                    del self._run_log_lines[:1000]
        except Exception:
            pass
        # 永久落盘：每次写入都带时间戳，关闭软件后仍可回溯；统一放 _poc_data/logs
        try:
            lg_path = self._current_log_path()
            os.makedirs(os.path.dirname(lg_path), exist_ok=True)
            with open(lg_path, "a", encoding="utf-8") as f:
                f.write(line)
        except OSError:
            pass
        def _append():
            self.log.configure(state="normal")
            self.log.insert("end", msg + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
            try:
                preview = msg if len(msg) <= 110 else msg[:110] + "…"
                self.log_preview_var.set(preview)
            except Exception:
                pass
        try:
            if threading.current_thread() is threading.main_thread():
                try:
                    _append()
                except Exception:
                    self.root.after(0, _append)
            else:
                self.root.after(0, _append)
        except Exception:
            try:
                _append()
            except Exception:
                print(msg)      # 界面不可用时至少留在控制台，绝不因写日志把线程带崩

    def _ui(self, fn):
        """把需要操作界面/弹窗的回调抛回主线程执行（供后台线程调用）。"""
        try:
            self.root.after(0, fn)
        except Exception:
            try:
                fn()
            except Exception as e:
                print(f"[界面回调失败] {type(e).__name__}: {e}")

    def _log_audit(self, audit: dict):
        """录入后自检结果汇总到日志；返回是否全部一致（件数/重量/货位）。"""
        for m in audit["mismatch"]:
            self._log(f"  [不符] {m['batch']} {m['grade']} 单据 {m['doc_pieces']}件/{m['doc_weight']} "
                      f"应 {m['want_pieces']}件/{m['want_weight']}")
            if not m.get("slot_ok", True):
                self._log(f"    [货位] 当前 {m.get('doc_slot') or '空'}，应选 {m.get('want_slot')}")
        for m in audit["missing"]:
            self._log(f"  [缺失] {m['batch']} {m['grade']} 应 {m['pieces']}件/{m['weight']}")
        for m in audit["extra"]:
            self._log(f"  [多余] {m['batch']} {m['grade']} {m['pieces']}件/{m['weight']}")
        if not audit["mismatch"] and not audit["missing"] and not audit["extra"]:
            self._log("  [自检] 本单件数/重量/货位全部一致。")
        return not (audit["mismatch"] or audit["missing"] or audit["extra"])


# ---------- 断点续跑：启动检查 / 续跑确认 ----------
    def _run_pending_startup_annotate(self):
        """启动自动连接 POC：等断点续跑检查/弹窗处理完再执行，避免和续跑窗抢 POC 前台与点击。"""
        if not getattr(self, "_pending_startup_annotate", False):
            return
        try:
            dlg = getattr(self, "_resume_dialog", None)
            dlg_alive = bool(dlg is not None and dlg.winfo_exists())
        except Exception:
            dlg_alive = False
        if dlg_alive:
            self._log("[启动] 断点续跑窗口还开着，暂缓自动连接 POC（选完/关掉后自动继续）")
            return
        if getattr(self, "_poc_io_busy", False) or getattr(self, "enh_busy", False):
            try:
                self.root.after(1500, self._run_pending_startup_annotate)
            except Exception:
                pass
            return
        self._pending_startup_annotate = False
        self._log("[启动] 断点续跑检查完成，开始连接 POC 比对已录明细…")
        try:
            self.annotate_poc_records()
        except Exception as e:
            self._log(f"[启动自动连接] 发起失败：{type(e).__name__}: {e}")

    def _check_resume_tasks(self):
        """重开助手时若发现未完成任务：提示『已完成 Y 条 / 共 X 条』，给三个选项：
        从断点继续 / 只重跑失败条目 / 重新开始。"""
        try:
            if self._resume_mod is None or getattr(self, "_adjust_running", False) or getattr(self, "enh_busy", False):
                self._run_pending_startup_annotate()
                return
            tp = self._resume_mod.TaskProgress()
            d = tp.active()
            if not d:
                self._run_pending_startup_annotate()
                return
            sm = tp.summary(d)
            tasks = d.get("tasks") or []
            exp_date = next((t.get("date") for t in tasks if t.get("date")), "") or self._target_date()
            exp_wh = next((t.get("warehouse") for t in tasks if t.get("warehouse")), "") or self._task_warehouse()
            dlg = tk.Toplevel(self.root)
            dlg.title("发现未完成任务（断点续跑）")
            dlg.transient(self.root)
            dlg.resizable(False, False)
            self._resume_dialog = dlg
            try:
                dlg.attributes("-topmost", True)
            except Exception:
                pass
            frm = ttk.Frame(dlg, padding=16)
            frm.pack(fill="both", expand=True)
            ttk.Label(frm, text=f"上次任务「{d.get('title') or d.get('flow') or '任务'}」尚未全部完成",
                      font=("Microsoft YaHei UI", 11, "bold")).pack(anchor="w")
            ttk.Label(frm, text=f"已完成 {sm['processed']} 条 / 共 {sm['total']} 条"
                                f"（已保存单据 {sm['done']} 条，已录入待保存 {sm.get('entered', 0)} 条，"
                                f"失败 {sm['failed']} 条，待执行 {sm['pending']} 条；"
                                f"下一条批号：{sm.get('next_batch') or '—'}；更新于 {d.get('updated') or '—'}）",
                      foreground="#1f4f8f", wraplength=560, justify="left").pack(anchor="w", pady=(6, 10))
            ttk.Label(frm, text=f"续跑前请确认：\n"
                                f"  ① POC 已打开并已登录\n"
                                f"  ② 日期已切到目标值：{exp_date}\n"
                                f"  ③ 仓库已切到目标值：{exp_wh}",
                      justify="left", foreground="#444").pack(anchor="w", pady=(0, 12))
            btns = ttk.Frame(frm)
            btns.pack(fill="x")

            def _go(mode, need_confirm=False):
                if need_confirm and not messagebox.askyesno(
                        "重新开始", "将把全部任务重置为『待执行』并从头开跑（已完成的也会重跑）。\n确认重新开始？", parent=dlg):
                    return
                # 用户选择续跑/重跑/重新开始：由续跑流程接管 POC，取消启动自动比对
                self._pending_startup_annotate = False
                self._resume_dialog = None
                dlg.destroy()
                self._resume_run(d, mode)

            def _later():
                self._resume_dialog = None
                dlg.destroy()
                self.root.after(250, self._run_pending_startup_annotate)

            dlg.protocol("WM_DELETE_WINDOW", _later)
            ttk.Button(btns, text=f"从断点继续（{sm['pending'] + sm['failed']} 条）",
                       command=lambda: _go("resume")).pack(side="left", padx=(0, 8))
            ttk.Button(btns, text=f"只重跑失败条目（{sm['failed']} 条）",
                       command=lambda: _go("failed")).pack(side="left", padx=(0, 8))
            ttk.Button(btns, text="重新开始",
                       command=lambda: _go("restart", True)).pack(side="left", padx=(0, 8))
            ttk.Button(btns, text="稍后处理（保留进度）", command=_later).pack(side="right")
            self._log(f"[断点续跑] 检测到未完成任务：已完成 {sm['processed']}/{sm['total']} 条"
                      f"（已保存单据 {sm['done']}，已录入待保存 {sm.get('entered', 0)}），"
                      f"失败 {sm['failed']}，待执行 {sm['pending']}，下一条批号={sm.get('next_batch') or '—'}；已弹出续跑选项")
        except Exception as e:
            try:
                self._log(f"[断点续跑] 启动检查异常: {type(e).__name__}: {e}")
            except Exception:
                pass

    def _resume_run(self, data: dict, mode: str):
        """按选择继续/只重跑失败/重新开始；续跑前确认 POC 已打开登录、日期和仓库已切到目标值。"""
        try:
            if (getattr(self, "_float_starting", False)
                    or getattr(self, "_float_run_started", 0.0)
                    or self._poc_automation_busy()):
                self._log("[断点续跑] 当前已有录入/读取任务在运行，已忽略本次续跑（避免并发开单重复）")
                messagebox.showwarning("已有任务在运行", "当前有录入或 POC 读取任务正在运行，请等它结束后再续跑。\n进度已保留。")
                return
            tp = self._resume_mod.TaskProgress()
            tp.attach_from_existing(data)
            ids = tp.select_ids(data, mode)
            if not ids:
                messagebox.showinfo("断点续跑", "没有需要重跑的任务。")
                return
            tasks = tp.tasks_by_ids(ids)
            flow = str(data.get("flow") or "")
            exp_date = next((t.get("date") for t in tasks if t.get("date")), "") or self._target_date()
            exp_wh = next((t.get("warehouse") for t in tasks if t.get("warehouse")), "") or self._task_warehouse()
            # 1) 确认 POC 已打开并登录（无登录窗口）
            try:
                from poc_outbound import find_window_by_title
                poc_h = find_window_by_title("POC", contains=True)
                login_h = find_window_by_title("用户登", contains=True) or find_window_by_title("登录", contains=True)
            except Exception:
                poc_h, login_h = None, None
            if not poc_h:
                messagebox.showwarning("续跑前确认未通过",
                                       "未检测到 POC 主窗口：请先打开并登录 POC，再回来点『从断点继续』。\n"
                                       "进度已保留，不会丢失。")
                self._log("[断点续跑] 未检测到 POC 窗口，续跑取消，进度保留")
                return
            if login_h:
                messagebox.showwarning("续跑前确认未通过",
                                       "检测到 POC 登录窗口：请先完成登录，再回来续跑。\n进度已保留。")
                self._log("[断点续跑] POC 尚未登录，续跑取消，进度保留")
                return
            # 续跑前重新探测 POC 状态：进程/窗口句柄是否有效、是否被残留弹窗挡住（自动处理）、是否响应
            try:
                if hasattr(self._resume_mod, "probe_poc_before_resume"):
                    pinfo = self._resume_mod.probe_poc_before_resume(poc_h, log=self._log, cfg=self.cfg)
                else:
                    pinfo = {"ok": True, "reason": "", "popup": None}
            except Exception as _pe:
                pinfo = {"ok": False, "reason": f"续跑前探测异常：{type(_pe).__name__}: {_pe}", "popup": None}
            if not pinfo.get("ok"):
                self._log(f"[断点续跑] 续跑前 POC 状态探测未通过：{pinfo.get('reason')}；续跑取消，进度保留")
                messagebox.showwarning("续跑前确认未通过",
                                       f"{pinfo.get('reason') or 'POC 状态异常'}\n\n"
                                       "请确认 POC 已打开并响应后再续跑。\n进度已保留，不会丢失。")
                return
            _pp = pinfo.get("popup") or {}
            if _pp:
                self._log(f"[断点续跑] 续跑前残留弹窗已处理/探测：{( _pp.get('text') or _pp.get('title') or '')[:120]}"
                          f"（自动点击={_pp.get('button') if _pp.get('handled') else '未处理'}）")
            self._log("[断点续跑] 续跑前探测通过：POC 进程正常、窗口句柄有效、窗口响应正常、无未处理残留弹窗")
            cur_date = ""
            try:
                cur_date = self._target_date() if (self.sheet_var.get() or self.cfg.get("_resolved_sheet")) else ""
            except Exception:
                cur_date = ""
            tip = (f"共 {len(tasks)} 条任务待执行（模式：{'从断点继续' if mode == 'resume' else ('只重跑失败条目' if mode == 'failed' else '重新开始')}）。\n\n"
                   f"续跑前请确认：\n"
                   f"  1) POC 已打开并登录 ✔\n"
                   f"  2) 单据/列表日期已切到：{exp_date}" + (f"（助手当前页签 {cur_date}）" if cur_date else "") + "\n"
                   f"  3) 仓库已切到：{exp_wh}\n\n"
                   "确认已切好并继续？")
            if not messagebox.askyesno("续跑前确认", tip):
                return
            self._log(f"[断点续跑] 用户确认 POC 已登录、日期={exp_date}、仓库={exp_wh}，开始续跑 {len(tasks)} 条（flow={flow}, mode={mode}）")
            try:
                cur_wh = self._task_warehouse()
                if exp_wh and cur_wh and exp_wh != cur_wh:
                    self._log(f"[断点续跑] ⚠ 断点任务仓库={exp_wh} 与助手当前仓库={cur_wh} 不一致，请确认 POC 已切到任务仓库")
            except Exception:
                pass
            try:
                _smr = tp.summary()
                self._log(f"[断点续跑] 跳过已完成 {_smr['done']} 条、本次待执行 {len(tasks)} 条"
                          + (f"（另有已录入待保存 {_smr['entered']} 条未保存，将重新录入）" if _smr.get("entered") else ""))
            except Exception:
                pass
            self._run_progress = tp
            self._resume_flow_extra = data.get("extra") or {}
            # 还原保存/审核开关
            try:
                ex = data.get("extra") or {}
                if ex.get("save") is not None and hasattr(self, "adj_save_var"):
                    if flow == "adjust":
                        self.adj_save_var.set(bool(ex.get("save")))
                if ex.get("approve") is not None and hasattr(self, "adj_approve_var") and flow == "adjust":
                    self.adj_approve_var.set(bool(ex.get("approve")))
            except Exception:
                pass
            if flow == "adjust":
                ins = [t["item"] for t in tasks if t.get("kind") == "inbound"]
                outs = [t["item"] for t in tasks if t.get("kind") == "outbound"]
                if not ins and not outs:
                    self._log("[断点续跑] 进度文件里没有可续跑的补平条目")
                    return
                self._adjust_run_date = exp_date
                self._log(f"[断点续跑] 继续执行补平：补入 {len(ins)} 条 / 调减 {len(outs)} 条")
                self._do_adjust({"inbound": ins, "outbound": outs, "weight_tail": [], "manual": []},
                                reuse_progress=True)
                return
            rows = [t["item"] for t in tasks]
            if flow == "outbound":
                self._resume_task_date = exp_date
                self._begin_run_tracking("领用出库(续跑)")
                self.run_btn.configure(state="disabled")
                threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_outbound), "出库续跑"),
                                 args=(rows,), daemon=True).start()
            elif flow == "inbound_transfer":
                self._begin_run_tracking("调拨入库(续跑)")
                self.run_btn.configure(state="disabled")
                threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_transfer), "调拨续跑"),
                                 args=(rows, exp_date), daemon=True).start()
            elif flow in ("inbound_purchase", "inbound_mixed"):
                self._begin_run_tracking("采购入库(续跑)")
                groups = {}
                no_sup = []
                transfer_rows = []
                purchase_items = [r for r in rows if flow == "inbound_purchase" or r.get("kind") == "purchase"]
                for x in purchase_items:
                    sup = (x.get("supplier") or x.get("brand") or "").strip()
                    if not sup:
                        no_sup.append(x)
                    else:
                        groups.setdefault(sup, []).append(x)
                if flow == "inbound_mixed":
                    transfer_rows = [r for r in rows if r.get("kind") != "purchase"]
                self.run_btn.configure(state="disabled")
                if transfer_rows:
                    threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_mixed), "合并续跑"),
                                     args=(groups, no_sup, transfer_rows, exp_date), daemon=True).start()
                else:
                    threading.Thread(target=self._com_thread(self._wrap_run_session(self._run_inbound), "采购续跑"),
                                     args=(groups, no_sup, exp_date), daemon=True).start()
            else:
                messagebox.showinfo("断点续跑", f"未知的任务类型：{flow}")
        except Exception as e:
            self._log(f"[断点续跑] 续跑异常: {type(e).__name__}: {e}")
            messagebox.showerror("续跑失败", f"{type(e).__name__}: {e}")


# ================================================================
    # 日志控制浮窗（独立进程）：桥接线程 + 命令处理 + state.json 提供者
    # ================================================================
    def _init_float_window(self):
        ipc = getattr(self, "_float_ipc", None)
        if ipc is None:
            return
        try:
            ipc.ensure_dir()
            ipc.clear_stop_flag()
            ipc.clear_command()
            self._today_stats = ipc.load_daily_stats()
        except Exception:
            pass
        try:
            self._float_opts = dict(getattr(self, "_float_opts", None) or {})
            self._float_starting = False
            self._float_last_notice = None
            self._float_bridge = ipc.FloatBridge(
                log=self._log,
                state_provider=self._float_state,
                on_stop_flag=self._float_on_stop_flag,
                on_command=self._float_on_command,
                handlers={
                    "calibrate_window": self._float_calibrate_window,
                    "reconnect_poc": self._float_reconnect_poc,
                    "restart_poc_connection": self._float_restart_poc_connection,
                    "clean_logs": self._float_clean_logs,
                    "exit_assistant": self._float_exit_assistant,
                    "set_speed": self._float_set_speed,
                })
            self._float_bridge.start()
        except Exception as e:
            self._float_bridge = None
            self._log(f"[浮窗] 桥接线程启动失败：{type(e).__name__}: {e}")
        try:
            self._spawn_float_window()
            self._log("[浮窗] 日志控制浮窗已启动（独立进程，始终置顶；急了按浮窗『急停』或 Esc 均可 1 秒内停）")
        except Exception as e:
            self._log(f"[浮窗] 启动浮窗进程失败：{type(e).__name__}: {e}")

    def _on_open_float_window(self):
        """『更多操作 → 打开日志浮窗』：浮窗被手动关闭后可再次拉起。"""
        p = getattr(self, "_float_proc", None)
        try:
            if p is not None and p.poll() is None:
                self._log("[浮窗] 日志控制浮窗已在运行（如需置前，直接点右侧浮窗即可）")
                return
        except Exception:
            pass
        try:
            self._spawn_float_window()
            self._log("[浮窗] 已重新打开日志控制浮窗（独立进程，始终置顶）")
        except Exception as e:
            self._log(f"[浮窗] 打开浮窗失败：{type(e).__name__}: {e}")

    def _spawn_float_window(self):
        import subprocess
        import sys
        exe = sys.executable or ""
        pyw = os.path.join(os.path.dirname(exe), "pythonw.exe")
        if os.path.exists(pyw):
            exe = pyw
        script = os.path.join(HERE, "poc_float_window.py")
        if not os.path.exists(script):
            self._log("[浮窗] 未找到 poc_float_window.py，跳过启动")
            return
        flags = 0
        if os.name == "nt":
            flags = int(getattr(subprocess, "CREATE_NO_WINDOW", 0)) | int(getattr(subprocess, "DETACHED_PROCESS", 0))
        self._float_proc = subprocess.Popen(
            [exe, script, "--pid", str(os.getpid())],
            cwd=HERE, creationflags=flags, close_fds=True)

    def _close_float_window(self):
        """主程序退出时自动关闭浮窗进程（双保险：浮窗自己也按主程序 PID 存活退出）。"""
        ipc = getattr(self, "_float_ipc", None)
        p = getattr(self, "_float_proc", None)
        try:
            if p is not None and p.poll() is None:
                try:
                    p.terminate()
                except Exception:
                    pass
        except Exception:
            pass
        try:
            if ipc is not None:
                ipc.clear_stop_flag()
                st = ipc.read_state()
                if st:
                    st["pid"] = 0
                    st["state"] = "idle"
                    st["action"] = "助手已退出"
                    ipc.write_state(st)
        except Exception:
            pass

    def _on_app_close(self):
        """主窗口关闭：停桥接、关浮窗、退主循环。"""
        try:
            self._log("[退出] 关闭助手：正在停止浮窗与桥接线程…")
        except Exception:
            pass
        try:
            if getattr(self, "_float_bridge", None) is not None:
                self._float_bridge.stop()
        except Exception:
            pass
        try:
            self._close_float_window()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

    # ---------------- state.json 提供者（桥接线程每 ≤1s 调用，禁止读 tk 变量） ----------------
    def _capture_ui_run_opts(self):
        """主线程：读取主界面当前全部录入选项，供主界面按钮与浮窗『开始录入』共用同一份参数。"""
        title = self.record_dir.get()
        key, kinds = RECORD_TYPES.get(title, ("outbound", ("领用", "转出")))
        try:
            limit = int(self.limit_var.get() or 0)
        except Exception:
            limit = 0
        pv = bool(getattr(self, "preview_var", None) and self.preview_var.get())
        save = bool(getattr(self, "save_var", None) and self.save_var.get())
        approve = bool(getattr(self, "approve_var", None) and self.approve_var.get() and save)
        apply_poc = bool(getattr(self, "apply_var", None) and self.apply_var.get())
        ctx = dict(getattr(self, "_float_ctx", None) or {})
        try:
            ctx.setdefault("warehouse", self._task_warehouse())
            ctx.setdefault("direction", core.DIRECTIONS.get(self.direction.get(), self.direction.get()))
            ctx.setdefault("biz_date", self._target_date())
        except Exception:
            pass
        return {
            "title": title, "key": key, "kinds": list(kinds), "limit": limit,
            "preview": pv, "save": save, "approve": approve, "apply": apply_poc,
            "warehouse": str(ctx.get("warehouse") or ""),
            "direction": str(ctx.get("direction") or ""),
            "biz_date": str(self._target_date()),
            "dir_switching": bool(getattr(self, "_dir_switching", False)),
        }

    def _ui_sync(self, fn, timeout=5.0):
        """从后台线程安全读取主线程即时状态（用于浮窗继承主界面选项）。"""
        if threading.current_thread() is threading.main_thread():
            return fn()
        box, ev = {}, threading.Event()

        def _call():
            try:
                box["v"] = fn()
            except Exception as e:
                box["e"] = e
            finally:
                ev.set()
        try:
            self.root.after(0, _call)
        except Exception as e:
            raise RuntimeError(f"主界面不可用：{e}")
        if not ev.wait(timeout):
            raise TimeoutError("读取主界面选项超时")
        if "e" in box:
            raise box["e"]
        return box.get("v")

    def _float_refresh_opts(self):
        """主线程：把浮窗『开始录入』要用的界面选项 + 待录条数/件数快照成纯字典。
        桥接线程/浮窗启动线程只读这个字典，不碰 Tk 变量（主界面假死也能用）。"""
        try:
            u = self._capture_ui_run_opts()
            title, key, kinds, limit = u["title"], u["key"], u["kinds"], u["limit"]
            all_rows = [x for x in (self.rows or []) if x.get("kind") in kinds]
            review_rows = [x for x in all_rows
                           if x.get("record_state") == "待核对"
                           and x.get("brand_state") not in ("品牌待确认", "不入库-待确认", "不入库")]
            if limit > 0:
                review_rows = review_rows[:limit]
            rows = [x for x in all_rows
                    if x.get("brand_state") not in ("品牌待确认", "不入库-待确认", "不入库")
                    and not _ra.is_recorded_state(x.get("record_state")) and x.get("record_state") != "数量异常"
                    and x.get("record_state") != "待核对"]
            if limit > 0:
                rows = rows[:limit]
            n = len(rows)
            pcs = 0.0
            for x in rows:
                try:
                    pcs += float(x.get("pieces") or 0)
                except Exception:
                    pass
            review_n = len(review_rows)
            review_pcs = 0.0
            for x in review_rows:
                try:
                    review_pcs += float(x.get("pieces") or 0)
                except Exception:
                    pass
            ctx = dict(getattr(self, "_float_ctx", None) or {})
            try:
                ctx.setdefault("warehouse", u.get("warehouse") or self._task_warehouse())
                ctx.setdefault("direction", u.get("direction") or core.DIRECTIONS.get(self.direction.get(), self.direction.get()))
                ctx.setdefault("biz_date", u.get("biz_date") or self._target_date())
            except Exception:
                pass
            self._float_ctx = ctx
            self._float_opts = dict(u)
            self._float_opts.update({
                "dir_switching": bool(getattr(self, "_dir_switching", False)),
                "pending_n": n,
                "pending_pcs": round(pcs, 3),
                "pending_review_n": review_n,
                "pending_review_pcs": round(review_pcs, 3),
                "warehouse": str(ctx.get("warehouse") or ""),
                "direction": str(ctx.get("direction") or ""),
                "biz_date": str(ctx.get("biz_date") or ""),
                "preview_ui": bool(u.get("preview")),
            })
        except Exception:
            pass

    def _refresh_float_opts(self):
        """兼容短名调用。"""
        self._float_refresh_opts()

    def _float_notice(self, text: str):
        """给浮窗的即时提示（写入 state.json notice，浮窗日志区显示一行）。"""
        try:
            self._float_last_notice = {"text": str(text or ""), "ts": time.time()}
        except Exception:
            pass

    def _float_state(self):
        now = time.time()
        rc = getattr(self, "run_control", None)
        snap = {}
        if rc is not None:
            try:
                snap = rc.snapshot()
            except Exception:
                snap = {}
        state = str(snap.get("state") or "idle")
        next_act = str(snap.get("next_action") or "")
        tp = getattr(self, "_run_progress", None)
        total = done = 0
        if tp is not None and getattr(tp, "data", None):
            try:
                sm = tp.summary() or {}
                total = int(sm.get("total") or 0)
                done = int(sm.get("done") or 0) + int(sm.get("entered") or 0)
            except Exception:
                total = done = 0
        stage = str(getattr(self, "_float_stage", "") or "")
        # ---- 归一化阶段（浮窗按钮置灰用）：idle / running / paused / stopping ----
        if state in ("idle", ""):
            phase = "running" if getattr(self, "_float_starting", False) else "idle"
        elif state in ("paused", "step", "pause_pending"):
            phase = "paused"
        elif state in ("stop_pending", "stopping", "stopped"):
            phase = "stopping"
        else:
            phase = "running"
        # ---- 当前动作（大字） ----
        if state in ("idle", ""):
            action = "空闲 · 等待开始"
        elif state == "paused":
            action = f"⏸ 已{snap.get('pause_reason') or '暂停'} · 下一步：{next_act or '—'}"
        elif state == "pause_pending":
            action = "⏸ 暂停请求中…（下一个检查点生效）"
        elif state == "step":
            action = f"⏭ 单步 · 下一步：{next_act or '—'}"
        elif state == "stop_pending" or state == "stopping":
            action = "⏹ 急停中 · 正在收尾（保留断点）"
        elif state == "after_current_pending":
            action = "⏹ 本单录完后停止 · 正在录当前单据" + (f"（下一步：{next_act}）" if next_act else "")
        elif state == "after_current_done":
            action = "⏹ 本单已录完，按要求停止（断点已保留）"
        elif state == "stopped":
            action = "⏹ 已急停（断点已保留）"
        else:
            parts = ["录入中"]
            if stage:
                parts.append(stage)
            if total > 0:
                cur = min(total, done + (1 if next_act else 0))
                parts.append(f"{cur}/{total}")
            line = " ".join(p for p in parts[1:] if p) if len(parts) > 1 else ""
            act = f"正在{next_act}" if next_act and not str(next_act).startswith(("正在", "开单", "写", "保存", "审核")) else (next_act or "执行动作中")
            action = "录入中" + (f" {line}" if line else "") + f" · {act}"
            action = action.replace("  ", " ")
        # ---- POC 连接 ----
        pst = str(getattr(self, "poc_state", "unknown") or "unknown")
        if pst == "fail":
            poc = {"level": "bad", "text": "POC 断开 / 未响应"}
        elif pst == "ok":
            poc = {"level": "ok", "text": "POC 已连接"}
        else:
            poc = {"level": "off", "text": "POC 未连接"}
        # ---- 三灯 ----
        wd_busy = str(getattr(self, "_watchdog_busy_text", "") or "")
        paused = state in ("paused", "step", "pause_pending")
        if paused:
            lamp_wd = {"level": "warn", "text": "计时冻结(暂停)"}
        elif wd_busy:
            lamp_wd = {"level": "warn", "text": "POC 忙碌等待"}
        elif getattr(self, "_run_watchdog", None) is not None:
            lamp_wd = {"level": "ok", "text": "监控中"}
        else:
            lamp_wd = {"level": "ok", "text": "待命"}
        try:
            import poc_ledger as _led
            rows = ((_led.load() or {}).get("rows") or {})
            biz = str((self._float_ctx or {}).get("biz_date") or "")
            n_today = sum(1 for k in rows if str(k).startswith(biz)) if biz else 0
            lamp_dd = {"level": "ok", "text": f"台账 {n_today} 条"}
        except Exception:
            lamp_dd = {"level": "warn", "text": "台账不可读"}
        try:
            meta = core.cloud_cache_meta() or {}
        except Exception:
            meta = {}
        fver = meta.get("fver")
        if getattr(self, "_cloud_sync_busy", False):
            lamp_ds = {"level": "warn", "text": "云端检查中"}
        elif getattr(self, "_cloud_last_warn_key", ""):
            lamp_ds = {"level": "warn", "text": "云端有更新未拉取"}
        elif fver:
            lamp_ds = {"level": "ok", "text": f"云端最新 fver {fver}"}
        else:
            lamp_ds = {"level": "off", "text": "本地数据源"}
        # ---- 速度 / 耗时 / 缓存 ----
        try:
            speed = float((self.cfg.get("adaptive_control") or {}).get("floor", 0.30))
        except Exception:
            speed = 0.30
        started = float(getattr(self, "_float_run_started", 0.0) or 0.0)
        elapsed = int(now - started) if started and state not in ("idle", "") else 0
        try:
            log_path = self._current_log_path()
        except Exception:
            log_path = ""
        fopts = dict(getattr(self, "_float_opts", None) or {})
        return {
            "pid": os.getpid(),
            "app": "POC 出入库助手",
            "version": getattr(self._float_ipc, "APP_VERSION", "2026.12.29"),
            "state": state,
            "phase": phase,
            "action": action,
            "today": self._float_today_snapshot(),
            "poc": poc,
            "ctx": dict(self._float_ctx or {}),
            "pending": {
                "n": int(fopts.get("pending_n") or 0),
                "pcs": float(fopts.get("pending_pcs") or 0.0),
                "review_n": int(fopts.get("pending_review_n") or 0),
                "review_pcs": float(fopts.get("pending_review_pcs") or 0.0),
                "title": str(fopts.get("title") or ""),
                "direction": str(fopts.get("direction") or ""),
                "warehouse": str(fopts.get("warehouse") or ""),
                "biz_date": str(fopts.get("biz_date") or ""),
                "preview": bool(fopts.get("preview") or fopts.get("preview_ui")),
                "save": bool(fopts.get("save", True)),
                "approve": bool(fopts.get("approve", False)),
                "limit": int(fopts.get("limit") or 0),
            },
            "lamps": {"watchdog": lamp_wd, "dedupe": lamp_dd, "datasource": lamp_ds},
            "speed": round(speed, 2),
            "elapsed_sec": elapsed,
            "cache_mb": round(float(getattr(self, "_cache_mb", 0.0) or 0.0), 2),
            "cache_limit_mb": float(getattr(self, "_cache_limit_mb", 500.0) or 500.0),
            "log_path": log_path,
            "notice": dict(getattr(self, "_float_last_notice", None) or {}) or None,
        }

    def _float_today_snapshot(self):
        ipc = getattr(self, "_float_ipc", None)
        try:
            with self._today_lock:
                d = self._today_stats
                if ipc is not None and (not isinstance(d, dict) or d.get("date") != ipc.today_str()):
                    d = ipc.load_daily_stats()
                    self._today_stats = d
                d = dict(d or {})
        except Exception:
            d = {}
        sn = int(d.get("success_n") or 0)
        fn = int(d.get("fail_n") or 0)
        kn = int(d.get("skip_n") or 0)
        tot = sn + fn + kn
        d["rate"] = round(sn / tot, 4) if tot else 0.0
        return d

    def _float_accumulate_outcomes(self, outcomes):
        """把一批条目终态累计进今日统计（浮窗：成功/失败/跳过 单数+件数）。"""
        ipc = getattr(self, "_float_ipc", None)
        if ipc is None or not outcomes:
            return
        try:
            agg = self._outcome_totals(list(outcomes))
            # 只有“保存并回读 POC 列表确认成功”的才计成功；待确认/失败不计
            ok_n, ok_p, _ = agg(("成功", "已存草稿"))
            fail_n, fail_p, _ = agg(("建档失败", "失败", "待确认"))
            skip_n, skip_p, _ = agg(("跳过",))
            if not (ok_n or fail_n or skip_n):
                return
            with self._today_lock:
                d = ipc.load_daily_stats()
                d["success_n"] = int(d.get("success_n") or 0) + ok_n
                d["success_pcs"] = round(float(d.get("success_pcs") or 0.0) + ok_p, 3)
                d["fail_n"] = int(d.get("fail_n") or 0) + fail_n
                d["fail_pcs"] = round(float(d.get("fail_pcs") or 0.0) + fail_p, 3)
                d["skip_n"] = int(d.get("skip_n") or 0) + skip_n
                d["skip_pcs"] = round(float(d.get("skip_pcs") or 0.0) + skip_p, 3)
                ipc.save_daily_stats(d)
                self._today_stats = d
        except Exception as e:
            try:
                self._log(f"[浮窗] 今日统计累计失败：{type(e).__name__}: {e}")
            except Exception:
                pass

    def _float_accumulate_outbound(self, res):
        ipc = getattr(self, "_float_ipc", None)
        if ipc is None or not isinstance(res, dict):
            return
        try:
            def _pcs(it):
                try:
                    return float((it or {}).get("pieces") or 0)
                except Exception:
                    return 0.0
            succ = list(res.get("success") or [])
            fail = list(res.get("failed") or [])
            ex = list(res.get("existing") or [])
            ok_n, ok_p = len(succ), sum(_pcs(x if isinstance(x, dict) else (x[0] if isinstance(x, (list, tuple)) and x else {})) for x in succ)
            fail_n = len(fail)
            fail_p = sum(_pcs(x[0] if isinstance(x, (list, tuple)) and x else x) for x in fail)
            skip_n, skip_p = len(ex), sum(_pcs(x) for x in ex)
            if not (ok_n or fail_n or skip_n):
                return
            with self._today_lock:
                d = ipc.load_daily_stats()
                d["success_n"] = int(d.get("success_n") or 0) + ok_n
                d["success_pcs"] = round(float(d.get("success_pcs") or 0.0) + ok_p, 3)
                d["fail_n"] = int(d.get("fail_n") or 0) + fail_n
                d["fail_pcs"] = round(float(d.get("fail_pcs") or 0.0) + fail_p, 3)
                d["skip_n"] = int(d.get("skip_n") or 0) + skip_n
                d["skip_pcs"] = round(float(d.get("skip_pcs") or 0.0) + skip_p, 3)
                ipc.save_daily_stats(d)
                self._today_stats = d
        except Exception:
            pass

    def _consume_after_current_if_any(self):
        rc = getattr(self, "run_control", None)
        if rc is None:
            return False
        try:
            if rc.after_current_requested():
                return bool(rc.consume_after_current())
        except Exception:
            pass
        return False

    # ---------------- command.json 统一命令回调（桥接线程；不依赖主界面消息循环） ----------------
    def _float_on_command(self, action, cmd):
        """浮窗 → 主程序统一控制命令：start/start_rehearsal/pause/resume/abort/stop_after_current。
        桥接线程 0.2s 轮询读取（执行后由桥接删除 command.json）；主界面假死时同样有效。"""
        rc = getattr(self, "run_control", None)
        act = str(action or "").strip().lower()
        if act in ("start", "start_rehearsal"):
            if (rc is not None and rc.is_active()) or self._poc_automation_busy():
                self._log("[浮窗] 收到开始命令，但当前已有任务在运行 → 忽略（禁止重复开始）")
                self._float_notice("当前已有任务在运行，已忽略重复的开始命令")
                return
            if getattr(self, "_float_starting", False):
                self._log("[浮窗] 收到开始命令，正在启动中 → 忽略重复命令")
                return
            self._log(f"[浮窗] 收到开始命令 action={act}（command.json）→ 走与主界面『开始录入』相同的主流程")
            self._float_notice("")
            threading.Thread(target=self._float_start_thread, args=(act,), daemon=True).start()
        elif act == "pause":
            ok = bool(rc is not None and rc.request_pause("浮窗暂停"))
            self._log(f"[浮窗] 暂停命令（command.json）：{'已受理，下一个检查点生效（看门狗计时冻结）' if ok else '当前没有运行中的任务 → 已忽略'}")
            if not ok:
                self._float_notice("当前没有运行中的任务，暂停命令已忽略")
        elif act == "resume":
            ok = bool(rc is not None and rc.request_resume("浮窗继续"))
            self._log(f"[浮窗] 继续命令（command.json）：{'已受理' if ok else '当前未处于暂停状态 → 已忽略'}")
            if not ok:
                self._float_notice("当前未处于暂停状态，继续命令已忽略")
        elif act == "abort":
            ok = bool(rc is not None and rc.request_stop("abort", reason="浮窗急停（command.json）",
                                                        via="float_command"))
            self._log(f"[浮窗] 急停命令（command.json）：{'已受理，下一个检查点立即停止并保留断点' if ok else '当前没有运行中的任务 → 已忽略'}")
            if not ok:
                self._float_notice("当前没有运行中的任务，急停命令已忽略")
        elif act == "stop_after_current":
            ok = bool(rc is not None and rc.request_stop("after_current", reason="浮窗：本单录完后停止",
                                                        via="float_command"))
            self._log(f"[浮窗] 本单录完后停止命令（command.json）：{'已受理' if ok else '当前没有运行中的任务 → 已忽略'}")
            if not ok:
                self._float_notice("当前没有运行中的任务，本单录完后停止已忽略")
        else:
            self._log(f"[浮窗] 未知控制命令 action={act}（已忽略）")

    def _float_start_thread(self, action):
        """浮窗发起的开始：与主界面按钮读取同一份当前录入选项，在独立线程跑同一套主流程。"""
        self._float_starting = True
        try:
            time.sleep(0.05)
            # 继承主界面当前全部录入选项（保存/审核/只录前N/预演/连接POC），不再强制“草稿不审核”
            opts = None
            try:
                opts = self._ui_sync(self._capture_ui_run_opts, timeout=5.0)
            except Exception as e:
                self._log(f"[浮窗启动] 读取主界面选项失败，退回最近一次快照：{type(e).__name__}: {e}")
            if not isinstance(opts, dict):
                fo = dict(getattr(self, "_float_opts", None) or {})
                opts = dict(fo)
                opts.setdefault("preview", bool(fo.get("preview_ui")))
                opts.setdefault("save", True)
                opts.setdefault("approve", False)
                opts.setdefault("apply", True)
            opts = dict(opts)
            opts["_from_float"] = True
            self._log(f"[浮窗启动] 继承主界面选项：预演={bool(opts.get('preview'))}、保存={bool(opts.get('save'))}、"
                      f"审核={bool(opts.get('approve'))}、只录前N={int(opts.get('limit') or 0)}、"
                      f"连接POC={bool(opts.get('apply', True))}")
            self.start_run(via="float", action=action, opts=opts)
        except Exception as e:
            self._log(f"[浮窗启动] 启动失败：{type(e).__name__}: {e}")
            self._float_notice(f"浮窗启动失败：{e}")
        finally:
            self._float_starting = False

    # ---------------- stop.flag 回调（桥接线程） ----------------
    def _float_on_stop_flag(self, mode, flag):
        rc = getattr(self, "run_control", None)
        if rc is None or not rc.is_active():
            self._log(f"[浮窗] 收到停止标志 mode={mode}，但当前没有运行中的任务 → 已忽略并清除 stop.flag")
            return False
        if str(mode).lower() in ("after_current", "aftercurrent", "after"):
            return bool(rc.request_stop("after_current", reason="浮窗：本单录完后停止", via="float_flag"))
        ok = bool(rc.request_stop("abort", reason="浮窗急停（stop.flag）", via="float_flag"))
        if not ok:
            self._log(f"[浮窗] 收到急停 stop.flag，但没有活动任务 → 已忽略并清除标志")
        return ok

    # ---------------- 浮窗命令处理（桥接线程；需要界面的用 self._ui 抛回主线程） ----------------
    def _float_set_speed(self, payload):
        try:
            v = round(float(payload.get("value")), 2)
        except Exception:
            return "[浮窗] 设置操作速度失败：数值无效"
        v = max(0.10, min(3.0, v))
        old = dict((self.cfg.get("adaptive_control") or {}))
        cap = float(old.get("cap", 3.00) or 3.00)
        cap = max(round(v + 0.05, 2), cap) if v < 3.0 else 3.05
        new = {"floor": v, "cap": round(cap, 2), "step": 0.05, "up_step": 0.20}
        self.cfg["adaptive_control"] = new
        try:
            self._save_cfg()
        except Exception:
            pass
        try:
            if self._adaptive_mod is not None:
                self._adaptive_mod.AdaptiveTuner().set_settings(floor=v, cap=round(cap, 2), step=0.05, up_step=0.20)
        except Exception as e:
            self._log(f"[浮窗] 写入自适应调速失败（仅配置生效）：{e}")
        self._log(f"[浮窗] 操作速度已设为 {v:.2f}s（最小动作间隔 floor={v:.2f}，上限 cap={cap:.2f}，平滑 step=0.05 / up_step=0.20）")
        return ""

    def _float_calibrate_window(self, payload):
        """浮窗『校准窗口』：重新定位 POC 主窗 → 最大化置前 → 记录窗口区域 → 清控件定位缓存。"""
        import time as _t
        res = "[浮窗] 校准窗口："
        try:
            import win32gui
            import win32con
            title = str(self.cfg.get("poc_window_title") or "POC")
            hwnd = int(win32gui.FindWindow(None, title) or 0)
            if not hwnd:
                def _find(h, _l):
                    nonlocal hwnd
                    try:
                        if win32gui.IsWindowVisible(h) and title.lower() in (win32gui.GetWindowText(h) or "").lower():
                            hwnd = hwnd or h
                    except Exception:
                        pass
                    return True
                win32gui.EnumWindows(_find, None)
            if not hwnd:
                self._log(res + f"未找到标题包含「{title}」的 POC 主窗口（请先打开 POC）")
                return res + "失败：未找到 POC 主窗口"
            try:
                win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
                win32gui.SetForegroundWindow(hwnd)
            except Exception:
                pass
            _t.sleep(0.4)
            l, t, r, b = win32gui.GetWindowRect(hwnd)
            cleared = 0
            try:
                if self._adaptive_mod is not None:
                    tuner = self._adaptive_mod.AdaptiveTuner()
                    loc = (tuner.data or {}).get("_locators")
                    if isinstance(loc, dict) and loc:
                        cleared = len(loc)
                        tuner.data["_locators"] = {}
                        tuner._save()
            except Exception:
                pass
            msg = (f"{res}已重新定位 POC 主窗口 句柄=0x{hwnd:X}，区域=({l},{t})-({r},{b}) "
                   f"{r - l}x{b - t}，已最大化并置前；清除控件定位缓存 {cleared} 项，下次动作重新识别")
            self._log(msg)
            return ""
        except Exception as e:
            self._log(f"{res}失败：{type(e).__name__}: {e}")
            return res + f"失败：{e}"

    def _float_reconnect_poc(self, payload):
        self._ui(self.reconnect_poc)
        return "[浮窗] 已提交『重连 POC』给助手主界面处理（若主界面卡死不会执行，可改点『重启 POC 连接』）"

    def _float_restart_poc_connection(self, payload):
        """浮窗『重启 POC 连接』：不关闭 POC 程序，后台重新创建 COM 会话并重新附着 POC 主窗。"""
        def _work():
            import poc_com
            try:
                with poc_com.ComSession(self._log, "重启POC连接") as sess:
                    if sess.error:
                        why = f"COM 初始化失败：{sess.error}"
                        self._log(f"[浮窗] 重启 POC 连接失败：{why}")
                        self._ui(lambda m=why: self._set_poc_fence(False, m))
                        return
                    from poc_outbound import PocClient, ANCHORS
                    rt = dict(self.cfg["runtime"])
                    rt["dry_run"] = True
                    cl = PocClient(rt, ANCHORS, full_cfg=self.cfg)
                    cl.attach()
                self._log("[浮窗] 重启 POC 连接成功：已释放旧连接并重新附着 POC 主窗口（未关闭 POC 程序）")
                self._ui(lambda: self._set_poc_fence(True))
            except Exception as e:
                reason = ""
                try:
                    reason = poc_com.describe(e)
                except Exception:
                    reason = f"{type(e).__name__}: {e}"
                self._log(f"[浮窗] 重启 POC 连接失败：{reason}")
                self._ui(lambda m=reason: self._set_poc_fence(False, m))
        threading.Thread(target=self._com_thread(_work, "重启POC连接"), daemon=True).start()
        return ""

    def _float_clean_logs(self, payload):
        lm = getattr(self, "_log_manager", None)
        if lm is None:
            return "[浮窗] 清理日志失败：日志管理器未加载"
        try:
            res = lm.archive_and_clear()
            moved = len(res.get("moved") or [])
            cleared = len(res.get("cleared") or [])
            self._log(f"[浮窗] 清理日志完成：归档 {moved} 个文件 → {res.get('archive') or ''}；当期运行日志已清空 {cleared} 个")
            return ""
        except Exception as e:
            self._log(f"[浮窗] 清理日志失败：{type(e).__name__}: {e}")
            return ""

    def _float_exit_assistant(self, payload):
        self._ui(self._float_do_exit_assistant)
        return ""

    def _float_do_exit_assistant(self):
        try:
            self._log("[浮窗] 点击『退出助手』：停止当前任务（如有）并退出助手主程序，浮窗随之退出")
        except Exception:
            pass
        try:
            rc = getattr(self, "run_control", None)
            if rc is not None and rc.is_active():
                rc.request_stop("abort", reason="浮窗：退出助手", via="float")
        except Exception:
            pass
        try:
            if getattr(self, "_float_bridge", None) is not None:
                self._float_bridge.stop()
        except Exception:
            pass
        try:
            self._close_float_window()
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
    if _tb is not None:
        root = _tb.Window(themename="bootstrap-light")
        try:
            root._uik_bootstrap = True
        except Exception:
            pass
    else:
        root = tk.Tk()
    AssistantApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
