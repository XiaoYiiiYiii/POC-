# -*- coding: utf-8 -*-
"""
POC 原料领用出库 半自动录入脚本
=================================
已实测跑通的界面流程（1920×1080 / DPI100 / POC 最大化）：
  1. 列表页【新增】 → 圆形菜单点【直接出库】
  2. 单据窗点出库区【新增】 → 弹出存货明细窗（标题“查询”）
  3. 搜索框粘贴批号 → 搜索 → 勾选唯一行 → 双击该行带回单据
  4. 明细最新行双击件数格 → 录入件数 → 回车（重量按单件重自动算出）
  5. 重复 2-4 录完所有条，最后点【保存】（默认不审核）

重要限制（务必知悉）：
  * POC 库存表是 DevExpress 自绘，批号/件数/重量文本 UIA 读不到，
    脚本无法程序核对“搜索到的行是否就是目标批号”，只能靠搜索过滤 + 截图留档 + 人工复核。
  * 重量由件数×单件重自动带出；清单重量仅用于事后比对。
  * 默认 dry_run：只读表生成核对清单，不碰 POC。--apply 才操作；--save 才保存；--approve 才审核。

用法：
  python poc_outbound.py                  # 空跑：读表 + 导出核对清单 CSV
  python poc_outbound.py --apply          # 连接 POC 逐条录入，不保存、不审核
  python poc_outbound.py --apply --save   # 录完保存为待审核草稿
  python poc_outbound.py --excel "路径.xlsx" --sheet "12月6日 "
"""
import argparse
import csv
import ctypes
import functools
import json
import os
import re
import sys
import time
import threading

from adaptive_tuner import AdaptiveTuner
from poc_control_memory import ControlMemory

try:
    import openpyxl
except ImportError:
    print("缺少 openpyxl，请先 pip install openpyxl"); sys.exit(1)

HERE = os.path.dirname(os.path.abspath(__file__))

# 真实配置统一放 data/ ，缺失时从 config.example/ 模板自动生成（见 poc_paths.py）
try:
    from poc_paths import cfg as _cfg_path
except Exception:
    def _cfg_path(name, create=True):
        return os.path.join(HERE, name)

DEFAULT_CFG = _cfg_path("poc_outbound_config.json")
DEBUG_DIR = os.path.join(HERE, "debug_shots")


class ListPageNotReadyError(RuntimeError):
    """POC 目标列表页未就绪（页面标题/表格加载/查询状态未通过就绪检测）。
    info 里带 目标页面/等待耗时/重试次数/就绪结果/原因，供日志与弹窗明确提示。"""
    def __init__(self, message: str, info: dict = None):
        super().__init__(message)
        self.info = dict(info or {})


def _tuned_step(key: str):
    """装饰器：记录某操作步骤（开单/选表头/录入一行/保存/审核等）的耗时与成败，
    反馈给 AdaptiveTuner 按步长自动提速或失败回退（校验类方法不要用此装饰器）。"""
    def _deco(fn):
        @functools.wraps(fn)
        def _wrap(self, *args, **kwargs):
            t0 = time.time()
            ok = False
            try:
                r = fn(self, *args, **kwargs)
                ok = True
                return r
            finally:
                try:
                    tuner = getattr(self, "tuner", None)
                    if tuner is not None:
                        tuner.record(key, time.time() - t0, ok)
                except Exception:
                    pass
        return _wrap
    return _deco


class StockReadIncompleteError(RuntimeError):
    """POC『原料库存查询』读取不完整（行号/合计对不上或没读到底）。
    界面必须禁用『执行补平』并提示手动导入 POC 导出表。"""

    def __init__(self, msg, info=None):
        super().__init__(msg)
        self.info = info or {}


class AdjustDocOpenError(RuntimeError):
    """补平单据窗未能弹出（已按包含式标题匹配 + 超时 + 重试）。"""

# ---------- 坐标锚点（按 1920×1080、POC 最大化实测；分辨率变化需重校） ----------
ANCHORS = {
    "menu_direct": (1021, 347),     # 圆形菜单“直接出库”（文字中心，最大化 1920×1080 实测）
    "dlg_search_box": (500, 382),    # 弹窗批号搜索框
    "dlg_search_btn": (770, 382),   # 弹窗搜索按钮
    "dlg_clear_btn": (845, 382),    # 弹窗清除按钮
    # 领用出库「查询」窗：过滤框是存货名称自动补全，按批号过滤会清空列表，
    # 所以改为清空过滤 + 勾「显示0库存」后按批次逐行扫描（1920×1080 最大化实测）
    "ob_dlg_clear": (842, 363),
    "ob_dlg_zero_stock": (496, 354),
    "dlg_row_check": (333, 440),     # 弹窗首行复选框
    "dlg_row_qty": (1186, 440),      # 弹窗首行数量格（双击带回）
    "doc_qty_col_x": 1164,           # 单据明细件数列中心 X（实测 1110–1218）
    "doc_row1_y": 380,               # 单据明细首行中心 Y（实测可视首行 top=380）
    "doc_row_h": 21,                 # 明细行高（实测 21px；仅作 UIA 取不到时的回退）
    # 导航：一级菜单 + 二级图标（坐标按 UIA 实测矩形中心，1920×1080 / DPI100）
    "nav_menu_raw": (197, 45),
    "nav_icons": {
        "原料采购入库列表": (60, 86),
        "原料其它入库列表": (169, 86),
        "原料领用出库列表": (278, 86),
        "原料其它出库列表": (387, 86),
        "原料库存查询": (491, 86),
        "原料库存明细": (576, 86),
        "我的领用": (656, 86),
    },
    # 出库单基础信息字段（参照/下拉，坐标按空单实测矩形中心，1920×1080 最大化）
    "out_doc": {
        "operator_edit": (520, 181), "operator_open": (605, 181),
        "dept_edit": (184, 218), "dept_open": (277, 218),
        "receiver_edit": (520, 218), "receiver_open": (604, 218),
        "remark_edit": (698, 245),
        # 顶部工具栏按钮中心（UIA 可枚举，坐标为兜底）
        "toolbar_save": (41, 56),
        "toolbar_delete": (83, 56),
        "toolbar_approve": (125, 56),
        "toolbar_unapprove": (167, 56),
        "toolbar_preview": (209, 56),
        "toolbar_print": (251, 56),
    },
    # 入库单基础信息字段（实测 1920×1080 最大化；供应商必须每单选，操作人默认空）
    "in_doc": {
        "vendor_edit": (184, 219), "vendor_open": (277, 219),
        "operator_edit": (520, 181), "operator_open": (605, 181),
        "remark_edit": (518, 258),
        "toolbar_save": (41, 56),
        "toolbar_delete": (83, 56),
        "toolbar_approve": (125, 56),
        "toolbar_unapprove": (167, 56),
        "toolbar_preview": (209, 56),
        "toolbar_print": (251, 56),
    },
    # 入库单明细新增按钮 / 存货查询弹窗（弹窗是主窗子窗，用 UIA 按名字找）
    "in_detail_new_btn": (47, 334),
    "in_dlg_search_box": (820, 328),
    "in_dlg_search_btn": (1056, 328),
    "in_dlg_confirm_btn": (1075, 228),
    "in_qty_col_x": 1011,       # 单据明细【件数】列中心 X
    "in_weight_col_x": 1149,    # 单据明细【重量】列中心 X
}


def col_letter_to_index(letter: str) -> int:
    n = 0
    for ch in letter.upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def to_number(v):
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if s == "" or s.startswith("#"):
            return None
        try:
            return float(s)
        except ValueError:
            return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def load_config(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def read_outbound_rows(cfg: dict):
    cm = cfg["column_map"]
    col = {k: col_letter_to_index(v) for k, v in cm.items()}
    flt = cfg["filter"]

    wb = openpyxl.load_workbook(cfg["excel_path"], data_only=True)
    target = (cfg.get("sheet_name") or "").strip()
    ws = None
    visible = []
    for s in wb.sheetnames:
        try:
            if str(getattr(wb[s], "sheet_state", "visible")).lower() == "visible":
                visible.append(s)
        except Exception:
            pass
    pool = visible or list(wb.sheetnames)
    if target:
        for s in pool:
            if s.strip() == target:
                ws = wb[s]
                break
    if ws is None:
        ws = wb.active

    decimals = cfg.get("weight_decimals", 2)
    rows = []
    last_brand = ""
    for r in range(cfg["data_start_row"], ws.max_row + 1):
        brand_v = ws.cell(row=r, column=col.get("brand", 1)).value
        if brand_v is not None and str(brand_v).strip():
            last_brand = str(brand_v).strip()

        batch = ws.cell(row=r, column=col["batch_no"]).value
        batch = str(batch).strip() if batch is not None else ""
        pieces = to_number(ws.cell(row=r, column=col["out_qty_pieces"]).value)
        weight = to_number(ws.cell(row=r, column=col["out_weight"]).value)
        spec = ws.cell(row=r, column=col["spec"]).value
        grade = ws.cell(row=r, column=col["grade"]).value
        remark = ws.cell(row=r, column=col["remark"]).value

        if flt.get("pieces_must_be_positive", True) and (pieces is None or pieces <= 0):
            continue
        if flt.get("weight_and_pieces_both_required", False) and weight is None:
            continue
        if flt.get("skip_if_batch_empty", True) and not batch:
            continue
        if weight is not None:
            weight = round(weight, decimals)

        rows.append({
            "row": r,
            "brand": last_brand,
            "spec": str(spec).strip() if spec is not None else "",
            "grade": str(grade).strip() if grade is not None else "",
            "batch_no": batch,
            "pieces": pieces,
            "weight": weight,
            "remark": str(remark).strip() if remark is not None else "",
        })
    wb.close()
    return rows


def export_checklist(rows, out_path: str):
    with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["表内行", "品牌", "规格", "等级", "批号", "出库件数", "出库重量", "备注"])
        for x in rows:
            w.writerow([x["row"], x["brand"], x["spec"], x["grade"], x["batch_no"],
                        x["pieces"], x["weight"], x["remark"]])
    return out_path


# ---------- Win32 按标题找窗口 ----------
def find_window_by_title(title: str, contains: bool = False):
    user32 = ctypes.windll.user32
    found = []
    EP = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def cb(hwnd, _):
        if user32.IsWindowVisible(hwnd):
            n = user32.GetWindowTextLengthW(hwnd)
            if n > 0:
                buf = ctypes.create_unicode_buffer(n + 1)
                user32.GetWindowTextW(hwnd, buf, n + 1)
                hit = (title in buf.value) if contains else (buf.value == title)
                if hit:
                    found.append(hwnd)
        return True

    user32.EnumWindows(EP(cb), 0)
    return found[0] if found else None


class PocClient:
    # 类级兜底：兼容测试中 object.__new__(PocClient) 未走 __init__ 的用法
    _last_entry_hit = {}
    entry_template_warnings = []
    _last_entry_error = ""

    def __init__(self, cfg: dict, anchors: dict, full_cfg: dict = None):
        self.cfg = cfg
        self.anc = anchors
        self.full_cfg = full_cfg
        self.ua = None
        self.main = None
        self.main_hwnd = 0     # 主窗 HWND 整数缓存（供看门狗线程安全读取，不跨线程访问 UIA 对象）
        self.doc_hwnd = None
        self._shot_seq = 0
        self.run_id = ""
        self.warnings = []      # 录入过程中需要人工复核的提示（回传给界面日志）
        self.doc_anc = anchors.get("out_doc", {})   # 单据基础信息锚点（入库子类会换成 in_doc）
        self.tuner = AdaptiveTuner()
        self.control_memory = ControlMemory()
        self.current_control_page = ""
        self.preview_mode = bool((cfg or {}).get("preview_mode", False))
        self.shot_key_only = bool((cfg or {}).get("shot_key_only", True))
        self.tuner.set_mode("preview" if self.preview_mode else "normal")
        self.pause_check = None   # 可调用：POC 看门狗检查（异常/返回字符串即暂停）；由助手注入
        self.health_check = None  # 兼容别名
        self.on_heartbeat = None  # 可调用：每次心跳通知看门狗（防止“长时间无进展”误判）
        self.run_control = None   # RunControl：检查点（暂停/急停/单步）注入点，由助手注入
        self._last_heartbeat = time.time()
        self.doc_date = ""      # 单据日期强校验口径（助手选定的业务日期），空表示不校验
        # 库存读取结果诊断（read_stock 写入；界面据此展示完整性信息）
        self.stock_read_ok = None
        self.stock_read_info = {}
        # 视觉自适应入口定位（三级：UIA 接口 / OCR / OpenCV 模板；不依赖固定坐标和窗口标题）
        self._last_entry_hit = {}          # 入口名 -> 最近一次成功定位 {via,score,x,y,rect,scale}
        self.entry_template_warnings = []  # 连续靠图标命中达到阈值 → 建议补模板图的入口
        self._last_entry_error = ""

    # ---- 页面控件记忆库 ----
    def set_preview_mode(self, flag: bool):
        self.preview_mode = bool(flag)
        try:
            self.tuner.set_mode("preview" if self.preview_mode else "normal")
        except Exception:
            pass

    def _mem_log(self, msg: str):
        try:
            log = self._ensure_log()
            if callable(log):
                log(msg)
                return
        except Exception:
            pass
        print(msg)

    def ensure_control_memory(self, page: str, scope=None, force: bool = False):
        """首次进入页面：扫描控件位置/类型/下拉可选值写入本地记忆库；
        之后若页面尺寸与多数控件仍匹配则直接复用，不重复扫描。"""
        scope = scope or self.main
        self.current_control_page = str(page or "")
        if scope is None:
            return {}
        try:
            rec = {} if force else self.control_memory.page_matches(page, scope)
            if rec:
                self._mem_log(f"[控件记忆] 页面「{page}」命中记忆库：控件 {len(rec.get('controls') or [])} 个、"
                              f"下拉 {len(rec.get('dropdowns') or {})} 组，优先复用（累计复用 {rec.get('reuse_count', 0)} 次）")
                return rec
            rec = self.control_memory.remember_page(page, scope)
            self._mem_log(f"[控件记忆] 首次/页面变化，已扫描「{page}」：控件 {len(rec.get('controls') or [])} 个、"
                          f"下拉 {len(rec.get('dropdowns') or {})} 组，已写入 {os.path.basename(self.control_memory.path)}")
            return rec
        except Exception as e:
            self._mem_log(f"[控件记忆] 页面「{page}」扫描失败（回退常规定位）：{type(e).__name__}: {e}")
            return {}

    def memory_control(self, page: str, key: str, scope, locator_fn=None, options=None):
        """优先从控件记忆库取；位置/类型对不上自动回退 locator_fn 并回写记忆。"""
        try:
            ctrl, src = self.control_memory.locate(page, key, scope, locator_fn=locator_fn)
            if ctrl is not None and options:
                self.control_memory.remember_dropdown(page, key, options)
            return ctrl
        except Exception:
            try:
                return locator_fn() if locator_fn is not None else None
            except Exception:
                return None

    def remember_dropdown_options(self, page: str, label: str, rows):
        """把本次参照弹窗实际读到的可选值并入记忆库（下拉可选值越用越全）。"""
        vals = []
        for r in rows or []:
            try:
                if isinstance(r, dict):
                    for k in ("名称", "值", "供应商", "供应商名称"):
                        v = (r.get(k) or {}).get("value") if isinstance(r.get(k), dict) else None
                        if v:
                            vals.append(str(v).strip())
                            break
                    else:
                        for v in r.values():
                            if isinstance(v, dict) and v.get("value"):
                                vals.append(str(v["value"]).strip())
                                break
                else:
                    vals.append(str(r).strip())
            except Exception:
                pass
        try:
            self.control_memory.remember_dropdown(page, label, vals)
        except Exception:
            pass

    def _is_key_shot(self, tag: str) -> bool:
        t = str(tag or "").lower()
        keys = ("doc_open", "in_doc_open", "transfer_doc_open", "base_info",
                "saved", "approved", "doc_date", "关键", "保存", "审核")
        return any(k in t for k in keys)

    # ---- 基础 ----
    def attach(self):
        import uiautomation as ua
        self.ua = ua
        self._ensure_main_window()
        os.makedirs(DEBUG_DIR, exist_ok=True)
        try:
            import log_manager
            self.run_id = self.run_id or log_manager.current_run_id(create=False) or log_manager.begin_run()
        except Exception:
            pass

    def _ensure_main_maximized(self):
        """录入前确认 POC 主窗处于最大化；窗口化/被别人还原时自动最大化。

        锚点坐标按最大化实测，窗口化后布局偏移会让点击落到别处，故一律先最大化。
        返回 (是否已最大化, 是否本次自动修正)。
        """
        try:
            import win32con
            import win32gui
            user32 = ctypes.windll.user32
            hwnd = None
            try:
                hwnd = self.main.NativeWindowHandle
            except Exception:
                hwnd = None
            if not hwnd:
                return False, False
            if user32.IsZoomed(hwnd):      # pywin32 不提供 IsZoomed，走 ctypes
                return True, False
            print("  [窗口] POC 主窗不是最大化，自动最大化后继续")
            win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
            time.sleep(0.5)
            return bool(user32.IsZoomed(hwnd)), True
        except Exception:
            return False, False

    def _maximize_main_window(self):
        """把 POC 主窗恢复到最大化，统一到实测的全屏坐标系。

        实测坐标按 1920×1080 最大化取的；主窗处于窗口化时布局/坐标会偏移，
        自绘界面不能可靠缩放映射，故一律最大化后再操作。可在 runtime.force_maximize 关闭。
        """
        if not (self.full_cfg or {}).get("runtime", {}).get("force_maximize", True):
            return
        user32 = ctypes.windll.user32
        hwnd = self.main.NativeWindowHandle
        if not hwnd:
            return
        SW_MAXIMIZE = 3
        user32.ShowWindow(hwnd, SW_MAXIMIZE)
        time.sleep(0.6)

        class RECT(ctypes.Structure):
            _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                        ("right", ctypes.c_long), ("bottom", ctypes.c_long)]
        rc = RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rc))
        sw = user32.GetSystemMetrics(0)
        sh = user32.GetSystemMetrics(1)
        print(f"  主窗矩形=({rc.left},{rc.top},{rc.right},{rc.bottom}) 屏幕={sw}x{sh}")
        if (rc.right - rc.left) < sw - 40 or (rc.bottom - rc.top) < sh - 40:
            print("  [警告] 主窗未占满屏幕，界面坐标可能错位，请确认 POC 已最大化")
        # 比对实测坐标系分辨率（anchors.resolution 形如 "1920x1080, DPI100"）
        import re
        res = (self.full_cfg or {}).get("anchors", {}).get("resolution", "")
        m = re.search(r"(\d+)\s*x\s*(\d+)", res)
        if m:
            exp_w, exp_h = int(m.group(1)), int(m.group(2))
            if sw != exp_w or sh != exp_h:
                print(f"  [警告] 屏幕 {sw}x{sh} 与实测坐标系 {exp_w}x{exp_h} 不符，坐标可能错位")

    def _force_front(self, hwnd, maximize: bool = True, pin: bool = False):
        """绕过 Windows 前台锁，把指定窗口提到最前（可选最大化）。
        POC 的圆形菜单 / 工具栏是自绘 overlay，只有窗口在前台且无遮挡时，
        坐标点击才会命中；被豆包/WPS 等窗口压住时点击会落到别窗、菜单随即关闭。
        注意 SW_MAXIMIZE 会清掉 topmost 标记，要置顶必须在它之后调 _pin。"""
        if not hwnd:
            return
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        orig_hwnd = int(hwnd)
        # 传入的可能是 MDI 子窗：SetForegroundWindow 只认顶层窗，先换到所属顶层主窗，
        # 否则子窗抢不到前台，后续坐标点击/粘贴会落到别的软件上（甚至误填搜索栏）。
        try:
            root = user32.GetAncestor(orig_hwnd, 2)  # GA_ROOT
            if root:
                hwnd = int(root)
        except Exception:
            pass
        cur_tid = kernel32.GetCurrentThreadId()
        fg = user32.GetForegroundWindow()
        fg_tid = user32.GetWindowThreadProcessId(fg, None)
        tgt_tid = user32.GetWindowThreadProcessId(hwnd, None)
        attached = []
        for tid in set(t for t in (fg_tid, tgt_tid) if t and t != cur_tid):
            try:
                if user32.AttachThreadInput(cur_tid, tid, True):
                    attached.append(tid)
            except Exception:
                pass
        try:
            # 已经最大化时不要再 SW_RESTORE→SW_MAXIMIZE：每次都会让 POC 闪一下窗口化/全屏化
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, 9)      # 仅最小化时恢复
            if maximize and not user32.IsZoomed(hwnd):
                user32.ShowWindow(hwnd, 3)      # 仅未最大化时才最大化
            user32.BringWindowToTop(hwnd)
            # 模拟 Alt 轻按可解除 Windows 对后台进程 SetForegroundWindow 的前台锁定
            try:
                user32.keybd_event(0x12, 0, 0, 0)
                user32.SetForegroundWindow(hwnd)
                user32.keybd_event(0x12, 0, 2, 0)
            except Exception:
                user32.SetForegroundWindow(hwnd)
            try:
                user32.SetFocus(hwnd)
            except Exception:
                pass
            if user32.GetForegroundWindow() != hwnd:
                # 仍被其它窗口压住时用临时 TOPMOST→NOTOPMOST 强制提到最前
                SWP = 0x0001 | 0x0002 | 0x0040  # NOSIZE | NOMOVE | SHOWWINDOW
                user32.SetWindowPos(hwnd, -1, 0, 0, 0, 0, SWP)  # HWND_TOPMOST
                user32.SetWindowPos(hwnd, -2, 0, 0, 0, 0, SWP)  # HWND_NOTOPMOST
                user32.SetForegroundWindow(hwnd)
            if orig_hwnd and orig_hwnd != int(hwnd):
                try:
                    user32.SetFocus(orig_hwnd)
                except Exception:
                    pass
        finally:
            for tid in attached:
                try:
                    user32.AttachThreadInput(cur_tid, tid, False)
                except Exception:
                    pass
        self._touch_progress()
        time.sleep(0.4)
        # 按用户要求：不把 POC 固定置顶（不再设 TOPMOST），仅临时提到前台。

    def _clipboard_api(self):
        """准备剪贴板相关 Win32 函数的签名（64 位下必须显式设指针类型，否则句柄被截断）。"""
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        kernel32.GlobalAlloc.restype = ctypes.c_void_p
        kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
        kernel32.GlobalLock.restype = ctypes.c_void_p
        kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
        kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
        user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
        user32.GetClipboardData.restype = ctypes.c_void_p
        return user32, kernel32

    def _set_clipboard(self, text):
        """写剪贴板（Unicode），OpenClipboard 被占用时重试；避开 pyperclip 偶发的
        OpenClipboard 句柄无效 (WinError 6)。"""
        text = str(text or "")
        user32, kernel32 = self._clipboard_api()
        for _ in range(5):
            if user32.OpenClipboard(0):
                try:
                    user32.EmptyClipboard()
                    data = text.encode("utf-16-le") + b"\x00\x00"
                    h = kernel32.GlobalAlloc(0x0002, len(data))  # GMEM_MOVEABLE
                    ptr = kernel32.GlobalLock(h)
                    ctypes.memmove(ptr, data, len(data))
                    kernel32.GlobalUnlock(h)
                    user32.SetClipboardData(13, h)  # CF_UNICODETEXT
                    return
                finally:
                    user32.CloseClipboard()
            time.sleep(0.2)
        import pyperclip
        pyperclip.copy(text)

    def _get_clipboard(self) -> str:
        """读剪贴板 Unicode 文本，带重试；取不到返回空串。"""
        user32, kernel32 = self._clipboard_api()
        for _ in range(5):
            if user32.OpenClipboard(0):
                try:
                    h = user32.GetClipboardData(13)  # CF_UNICODETEXT
                    if not h:
                        return ""
                    ptr = kernel32.GlobalLock(h)
                    if not ptr:
                        return ""
                    out = ctypes.wstring_at(ptr)
                    kernel32.GlobalUnlock(h)
                    return out
                finally:
                    user32.CloseClipboard()
            time.sleep(0.2)
        import pyperclip
        return pyperclip.paste() or ""

    def _ensure_main_window(self):
        """确保 POC 主窗就绪：已有主窗直接用；否则在登录窗自动登陆；都没有则先启动 exe。"""
        import subprocess
        lg = (self.full_cfg or {}).get("login", {})
        main_title = self.cfg.get("poc_window_title", "POC")
        login_title = lg.get("login_window_title", "用户登陆")

        # 1) 主窗已在
        self.main = self.ua.WindowControl(searchDepth=1, Name=main_title)
        if self.main.Exists(2):
            self._cache_main_hwnd()
            self.main.SetActive(); time.sleep(0.4)
            self._maximize_main_window()
            return

        # 2) 登录窗在 → 直接登陆
        login_win = self.ua.WindowControl(searchDepth=1, Name=login_title)
        if not login_win.Exists(3):
            # 3) 拉起 exe，再等登录窗
            exe = lg.get("exe_path")
            if exe and os.path.exists(exe):
                print("  未发现 POC，正在启动 ...")
                subprocess.Popen(exe)
                time.sleep(3.0)
            login_win = self.ua.WindowControl(searchDepth=1, Name=login_title)
            if not login_win.Exists(8):
                raise RuntimeError("未找到 POC 主窗或登录窗，请确认程序已启动")

        login_win.SetActive(); time.sleep(0.5)
        self._do_login(lg)

        # 登陆后轮询等主窗
        self.main = self.ua.WindowControl(searchDepth=1, Name=main_title)
        if not self.main.Exists(15):
            raise RuntimeError("登陆后未进入 POC 主窗")
        self._cache_main_hwnd()
        self.main.SetActive(); time.sleep(0.5)
        self._maximize_main_window()

    def _cache_main_hwnd(self):
        """在主线程把 POC 主窗 HWND 存成普通整数，供看门狗线程使用（避免跨线程读 UIA 句柄返回 0）。"""
        try:
            self.main_hwnd = int(self.main.NativeWindowHandle or 0)
        except Exception:
            pass
        return self.main_hwnd

    def _do_login(self, lg: dict):
        """在登录窗填账号密码并点登陆（坐标点击，不依赖自绘控件 Name）。"""
        import pyautogui, pyperclip
        acc = lg.get("account", "")
        pwd = lg.get("password", "")
        ax, ay = lg.get("account_edit", [969, 524])
        px, py = lg.get("password_edit", [969, 572])
        bx, by = lg.get("login_btn", [1045, 624])

        pyautogui.click(ax, ay); time.sleep(0.3)
        pyautogui.hotkey("ctrl", "a"); time.sleep(0.1)
        self._set_clipboard(acc); pyautogui.hotkey("ctrl", "v"); time.sleep(0.2)

        pyautogui.click(px, py); time.sleep(0.3)
        pyautogui.hotkey("ctrl", "a"); time.sleep(0.1)
        self._set_clipboard(pwd); pyautogui.hotkey("ctrl", "v"); time.sleep(0.2)

        # 登录按钮：先截屏识别「登录/登陆」按钮文字再点击，位置变了也能找到；识别不到才回退原坐标
        self._vision_click(["登录", "登陆", "确定"], anchor=(bx, by), label="登录按钮", retries=1)
        time.sleep(1.2)
        print("  已提交登陆")

    def _shot(self, tag: str = "", batch: str = ""):
        """成功截屏：默认只在关键节点留证，不再逐条明细截图；失败截图不受此限制。"""
        if self.shot_key_only and not self._is_key_shot(tag):
            return ""
        try:
            from PIL import ImageGrab
            import log_manager
            self._shot_seq += 1
            safe = re.sub(r'[\\/:*?"<>|]', "_", str(tag or "shot"))
            im = ImageGrab.grab()
            p = log_manager.save_success_shot(im, batch=batch, tag=f"{self._shot_seq:03d}_{safe}",
                                              run_id=self.run_id or None)
            if p:
                return p
            p = os.path.join(DEBUG_DIR, f"{self._shot_seq:03d}_{safe}.png")
            im.save(p)
            return p
        except Exception as e:
            print("  截图失败:", e)
            return ""

    # ---- 节奏控制：轮询就绪替代固定盲等 ----
    def _step(self) -> float:
        """基础步骤延迟（秒），取自 runtime.step_delay_ms，默认 0.18。"""
        return (self.cfg.get("step_delay_ms", 180) or 180) / 1000

    def _touch_progress(self):
        """只刷新看门狗“有进展”心跳，不触发暂停检查（供 V2 盲等/窗口激活时调用）。"""
        self._last_heartbeat = time.time()
        try:
            if self.on_heartbeat is not None:
                self.on_heartbeat()
        except Exception:
            pass

    def _heartbeat(self):
        """刷新心跳并执行 POC 健康检查；看门狗判定无响应时抛 PocPauseError 暂停。"""
        self._last_heartbeat = time.time()
        try:
            if self.on_heartbeat is not None:
                self.on_heartbeat()
        except Exception:
            pass
        # 看门狗在暂停前请求“重新激活窗口 + 重连接口”：在主线程（STA）重绑 UIA 句柄
        wd = getattr(self, "_watchdog", None)
        if wd is not None and getattr(wd, "need_reconnect", False):
            wd.need_reconnect = False
            try:
                h = int(getattr(self.main, "NativeWindowHandle", 0) or 0) or int(wd._hwnd() or 0)
                if h:
                    self.main = self.ua.ControlFromHandle(h)
                    self.main_hwnd = int(h)
                    self._force_front(h, maximize=True)
                    time.sleep(0.2)
            except Exception:
                pass
        chk = self.pause_check or self.health_check
        if chk is not None:
            r = chk()
            if r:
                try:
                    from poc_resume import PocPauseError
                    raise PocPauseError(str(r))
                except ImportError:
                    raise RuntimeError(str(r))
        # 运行控制检查点：暂停/急停/单步（必须在健康检查之后，避免暂停期间被误判）
        rc = self.run_control
        if rc is not None:
            rc.checkpoint()

    def _wait(self, predicate, timeout: float = 3.0, interval: float = 0.15) -> bool:
        """轮询 predicate() 为真立即返回 True；超时返回 False。
        每轮先心跳+健康检查：POC 卡死/消失立刻抛 PocPauseError 暂停，不硬点。"""
        deadline = time.time() + timeout
        while time.time() < deadline:
            self._heartbeat()
            try:
                if predicate():
                    self._last_heartbeat = time.time()
                    return True
            except Exception:
                pass
            time.sleep(interval)
        return False

    # ---- 自适应节奏：按实测就绪时间学习提速，失败自动回退 ----
    def _t_wait(self, key: str, predicate, timeout: float = 3.0, interval: float = 0.1) -> bool:
        """带学习的轮询等待；就绪耗时反馈给 tuner 收敛档位。前后做 POC 健康检查。"""
        self._heartbeat()
        r = self.tuner.wait(key, predicate, timeout=timeout, interval=interval)
        self._heartbeat()
        return r

    def _t_sleep(self, key: str):
        """纯盲等点：按当前档位等待（不含探测）。先确认 POC 健康再等。"""
        self._heartbeat()
        self.tuner.sleep(key)

    def _t_report(self, key: str, ok: bool):
        """无探测点的结果反馈：成功提速 / 失败回退。"""
        self.tuner.report(key, ok)

    # ---- 截图识别点击（控件位置变了也能重新找到；识别失败才回退原锚点） ----
    def _vision_click(self, targets, anchor=None, region=None, hwnd=None, label: str = "",
                      double: bool = False, retries: int = 1, pre_hover: bool = False,
                      prefer: str = "", settle: bool = True, log=print) -> bool:
        """先截屏识别目标文字/按钮，再点击识别到的中心；每步成败与耗时写入 AdaptiveTuner
        （连续成功按步长缩小间隔，失败立即加大一档并按新间隔重试）；识别/点击都失败才回退 anchor。
        targets 为目标文字/别名列表；返回 True 表示由截图识别命中，False 表示走了锚点回退或失败。"""
        import pyautogui
        if isinstance(targets, str):
            targets = [targets]
        targets = [str(t) for t in (targets or []) if str(t or "").strip()]
        label = label or (targets[0] if targets else "元素")
        key = "click." + label
        try:
            import poc_vision
        except Exception as e:
            poc_vision = None
            try:
                log(f"  [视觉点击] 截图识别模块不可用（{e}），回退锚点：{label}")
            except Exception:
                pass
        for attempt in range(max(0, int(retries)) + 1):
            t0 = time.time()
            cand = None
            if poc_vision is not None:
                try:
                    cand = poc_vision.find_text(targets, region=region, hwnd=hwnd,
                                                anchor=anchor, prefer=prefer)
                except Exception as e:
                    cand = None
                    try:
                        log(f"  [视觉点击] 识别异常（{type(e).__name__}: {e}）")
                    except Exception:
                        pass
            if cand is not None:
                x, y = int(cand["x"]), int(cand["y"])
                try:
                    if pre_hover:
                        pyautogui.moveTo(x, y, duration=0.15)
                        time.sleep(0.15)
                    if double:
                        pyautogui.doubleClick(x, y)
                    else:
                        pyautogui.click(x, y)
                    elapsed = time.time() - t0
                    self.tuner.record(key, elapsed, True)
                    try:
                        self.tuner.remember_locator(key, {
                            "via": "screenshot_ocr", "targets": targets,
                            "ocr_text": cand.get("text", ""), "xy": [x, y],
                            "score": cand.get("score"), "elapsed": round(elapsed, 3),
                            "fallback_anchor": list(anchor) if anchor else None,
                        })
                    except Exception:
                        pass
                    try:
                        log(f"  [视觉点击] {label} → 截图识别『{cand.get('text', '')}』"
                            f"({x},{y}) 得分={cand.get('score')}")
                    except Exception:
                        pass
                    if settle:
                        try:
                            time.sleep(min(3.0, float(self.tuner.get(key))))
                        except Exception:
                            pass
                    return True
                except Exception as e:
                    try:
                        log(f"  [视觉点击] {label} 识别到 ({x},{y}) 但点击异常：{type(e).__name__}: {e}")
                    except Exception:
                        pass
            # 未识别到：失败反馈（加大一档间隔），按新间隔等待后重试
            self.tuner.record(key, time.time() - t0, False)
            if attempt < retries and poc_vision is not None:
                try:
                    d = float(self.tuner.get(key))
                    log(f"  [视觉点击] {label} 截图未识别到，间隔加大到 {d:.2f}s 后重试"
                        f"（第 {attempt + 1}/{retries} 次重试）")
                    time.sleep(d)
                except Exception:
                    pass
        if anchor:
            try:
                ax, ay = int(anchor[0]), int(anchor[1])
                try:
                    log(f"  [视觉点击回退] {label} 截图识别未命中 → 回退锚点 ({ax},{ay})")
                except Exception:
                    pass
                if double:
                    pyautogui.doubleClick(ax, ay)
                else:
                    pyautogui.click(ax, ay)
                try:
                    self.tuner.remember_locator(key, {"via": "anchor_fallback", "targets": targets,
                                                      "xy": [ax, ay],
                                                      "updated_at": time.strftime("%Y-%m-%d %H:%M:%S")})
                except Exception:
                    pass
                time.sleep(min(3.0, float(self.tuner.get(key))))
            except Exception:
                pass
        return False

    def _vision_find_xy(self, targets, anchor=None, region=None, hwnd=None, prefer: str = "",
                        label: str = "", log=print):
        """只识别不点击：返回识别到的中心 (x,y)；识别不到回退 anchor。用于需要先返回坐标再统一点击的场景。"""
        if isinstance(targets, str):
            targets = [targets]
        targets = [str(t) for t in (targets or []) if str(t or "").strip()]
        key = "click." + (label or (targets[0] if targets else "元素"))
        t0 = time.time()
        try:
            import poc_vision
            cand = poc_vision.find_text(targets, region=region, hwnd=hwnd, anchor=anchor, prefer=prefer)
            if cand is not None:
                try:
                    self.tuner.record(key, time.time() - t0, True)
                    self.tuner.remember_locator(key, {"via": "screenshot_ocr", "targets": targets,
                                                      "ocr_text": cand.get("text", ""),
                                                      "xy": [cand["x"], cand["y"]], "score": cand.get("score")})
                except Exception:
                    pass
                try:
                    log(f"  [视觉定位] {label or targets} → 截图识别『{cand.get('text', '')}』"
                        f"({cand['x']},{cand['y']})")
                except Exception:
                    pass
                return (int(cand["x"]), int(cand["y"]))
        except Exception:
            pass
        try:
            self.tuner.record(key, time.time() - t0, False)
            if anchor:
                self.tuner.remember_locator(key, {"via": "anchor_fallback", "targets": targets,
                                                  "xy": [int(anchor[0]), int(anchor[1])]})
        except Exception:
            pass
        return tuple(anchor) if anchor else None

    def _wait_popup(self, timeout: float = 3.0):
        """等参照/存货浮窗子窗出现（走自适应档位 popup_wait：连续成功提速，失败加大一档）。"""
        try:
            return self._t_wait("popup_wait", lambda: self._topmost_popup() is not None,
                                timeout=max(timeout, 3.0), interval=0.1)
        except Exception:
            return self._wait(lambda: self._topmost_popup() is not None, timeout)

    def _verify_wait(self, key: str, predicate, timeout: float = 3.0, interval: float = 0.15) -> bool:
        """校验/回读专用等待：固定间隔，不参与自适应压缩。"""
        return self.tuner.verify_wait(key, predicate, timeout=timeout, interval=interval)

    def _wait_popup_close(self, timeout: float = 2.0):
        """等浮窗子窗关闭（确认带回后弹窗消失）。"""
        return self._wait(lambda: self._topmost_popup() is None, timeout)

    def _wait_child(self, title: str, timeout: float = 3.0):
        return self._wait(lambda: self._find_child(title) is not None, timeout)

    def _find_mdi_child(self, name: str):
        """在主窗 UIA 树找 MDI 子窗：先精确标题匹配，再包含式匹配（页面标题含目标列表名）。
        排除 POC 主窗本身（主窗标题会变成『XXX列表 - POC』，若把主窗当子窗会导致读到大窗里其它页签的控件）。"""
        exact = None
        partial = None
        try:
            main_h = getattr(self.main, "NativeWindowHandle", 0)
        except Exception:
            main_h = 0

        def walk(ctrl, depth=0):
            nonlocal exact, partial
            if depth > 8 or exact:
                return
            try:
                h = getattr(ctrl, "NativeWindowHandle", 0)
                is_main = bool(h) and h == main_h
                if not is_main and ctrl.ControlTypeName == "WindowControl":
                    nm = (ctrl.Name or "").strip()
                    if nm == name:
                        exact = ctrl; return
                    if partial is None and name and name in nm:
                        partial = ctrl
                for ch in ctrl.GetChildren():
                    walk(ch, depth + 1)
            except Exception:
                pass
        walk(self.main)
        return exact or partial

    def _find_child_hwnd(self, title: str):
        """按标题取窗口句柄：优先在主窗 UIA 树内找 MDI 子窗（先精确、再包含式模糊匹配，
        POC 单据窗标题常带后缀），找不到再回退顶层枚举（精确 → 包含式）。"""
        for child in (self._find_mdi_child(title), self._find_child(title)):
            if child is not None and child.NativeWindowHandle:
                h = child.NativeWindowHandle
                if ctypes.windll.user32.IsWindow(h):
                    return h
        h = find_window_by_title(title)
        if h:
            return h
        return find_window_by_title(title, contains=True)

    def _click_btn_in(self, scope, name: str):
        """UIA 找按钮并点击（记录步骤耗时/成败到自适应调速配置；异常时按加大后的间隔重试 1 次）。
        优先 UIA AutomationId 定位，不依赖固定屏幕坐标；UIA 找不到再截屏识别按钮文字。"""
        key = "uia_click." + str(name or "")
        last = None
        for attempt in range(2):
            t0 = time.time()
            try:
                btn = scope.ButtonControl(searchDepth=10, Name=name)
                if btn.Exists(2):
                    btn.Click()
                    self.tuner.record(key, time.time() - t0, True)
                    time.sleep(self.cfg["step_delay_ms"] / 1000)
                    return
                last = RuntimeError(f"未找到按钮: {name}")
            except Exception as e:
                last = e
            self.tuner.record(key, time.time() - t0, False)
            if attempt == 0:
                time.sleep(min(3.0, float(self.tuner.get(key))))
        # UIA 未找到：尝试按按钮文字截屏识别（限定在 scope 窗口范围内）
        try:
            hwnd = scope.NativeWindowHandle
        except Exception:
            hwnd = None
        if hwnd and self._vision_click([name], hwnd=hwnd, label=f"按钮_{name}", retries=0, prefer="top"):
            time.sleep(self.cfg["step_delay_ms"] / 1000)
            return
        raise last or RuntimeError(f"未找到按钮: {name}")

    # ---- 任意界面导航到目标列表：视觉自适应三级入口定位（不再依赖固定坐标/窗口标题） ----
    def _activate_poc_main(self):
        """激活 POC 主窗口到前台（每级定位/每次就绪探测前都先做）。"""
        try:
            hwnd = self.main.NativeWindowHandle
            if hwnd:
                self._force_front(hwnd, maximize=True)
                time.sleep(0.08)
        except Exception:
            pass

    def _ribbon_expanded(self) -> bool:
        """POC Ribbon 是否处于展开状态。
        展开时顶层『The Ribbon』Pane 高度约 155（底边约 147）；折叠时约 58（底边约 50）。
        兼容旧布局：也可能出现一个 0,50,1920,144 的空白 Pane。"""
        try:
            for ch in self.main.GetChildren():
                if ch.ControlTypeName != "PaneControl":
                    continue
                nm = (ch.Name or "").strip()
                r = ch.BoundingRectangle
                top = r.top if isinstance(getattr(r, "top", None), int) else r.top()
                bottom = r.bottom if isinstance(getattr(r, "bottom", None), int) else r.bottom()
                if nm == "The Ribbon":
                    return bottom > 80
                if not nm and top <= 60 and 60 <= (bottom - top) <= 180:
                    return True
        except Exception:
            pass
        return False

    def _select_ribbon_tab(self, tab_name: str = "原料管理", log=None):
        """确保切到指定 Ribbon 页签且 Ribbon 展开。
        注意：点击已选中的页签会折叠/展开 Ribbon，必须先判断选中态+展开态，绝不能盲点。"""
        try:
            import pyautogui
            tab = self.main.TabItemControl(searchDepth=10, Name=tab_name)
            if not tab.Exists(0.8):
                return
            selected = False
            try:
                selected = bool(tab.GetSelectionItemPattern().IsSelected)
            except Exception:
                selected = False
            need_click = (not selected) or (not self._ribbon_expanded())
            if not need_click:
                return
            self._force_front(int(self.main.NativeWindowHandle), maximize=True)
            time.sleep(0.2)
            r = tab.BoundingRectangle
            pyautogui.click(r.xcenter(), r.ycenter())
            time.sleep(0.6)
            if not self._ribbon_expanded():
                # 个别状态下第一次点击只切换选中不展开：再点一次把 Ribbon 展开
                self._force_front(int(self.main.NativeWindowHandle), maximize=True)
                time.sleep(0.15)
                pyautogui.click(r.xcenter(), r.ycenter())
                time.sleep(0.6)
        except Exception:
            pass

    def ensure_list_open_reuse(self, list_name: str, log=None):
        """需要某列表页时：已在工作区打开就直接激活复用（不关闭、不重开）；
        确实没打开才清理其它入库列表并用三级定位打开一次。返回 MDI 子窗控件或 None。"""
        log = log or self._ensure_log()
        existing = self._find_non_main_child(list_name)
        if existing is not None:
            try:
                self._force_front(int(self.main.NativeWindowHandle), maximize=True)
                time.sleep(0.12)
                activated = self._activate_mdi_child(existing)
                try:
                    self._force_front(existing.NativeWindowHandle, maximize=False)
                except Exception:
                    pass
                time.sleep(0.2)
            except Exception:
                activated = False
            self._trusted_open_list = list_name
            log(f"[页面切换] 目标页面={list_name} 已在工作区打开，直接激活复用（不关闭、不重开）"
                + ("；MDI 页签已切到最前" if activated else "；⚠ 未能确认切到最前，操作前会再次校验"))
            return existing
        if list_name in self.INBOUND_LIST_NAMES:
            try:
                self._close_inbound_lists(keep=list_name, log=log)
            except Exception:
                pass
        self._force_front(int(self.main.NativeWindowHandle), maximize=True)
        self.navigate_to(list_name)
        time.sleep(0.3)
        return self._find_non_main_child(list_name) or self._find_mdi_child(list_name)

    def navigate_to(self, list_name: str):
        """三级定位点击 POC 顶部入口（图标+文字），不使用固定坐标锚点：
        ① UIA 按控件名找按钮 → ② POC 顶部 OCR 识别入口文字 → ③ OpenCV 多尺度模板匹配
        templates/<入口名>.png（相似度>0.8 且唯一命中才点击；低分/多目标禁止点击并截图）。
        每级都先把 POC 主窗口激活到前台；每次命中把 命中方式/相似度/坐标 写日志。"""
        from poc_entry_locator import locate_and_click_entry, EntryLocateError
        try:
            hwnd = int(self.main.NativeWindowHandle)
        except Exception:
            hwnd = 0
        if not hwnd or not ctypes.windll.user32.IsWindow(hwnd):
            raise EntryLocateError("POC 主窗口未就绪，无法定位入口", info={"list_name": list_name, "ok": False})
        log = self._ensure_log()

        # 入库目标列表：目标页已打开且无残留单据窗 → 直接激活复用，保留其它列表页签不关闭
        # （多页签间用 MDI 激活切换即可；关闭再重开其它列表会白等 OCR 找入口 15~25 秒）。
        # 只有目标页确实没打开（或残留单据窗）时，才清掉其它旧列表后再走入口定位打开目标。
        if list_name in self.INBOUND_LIST_NAMES:
            try:
                existing = self._find_non_main_child(list_name)
                others = [nm for _c, _h, nm in self._all_non_main_children()
                          if nm and nm != list_name and not self._is_list_window_title(nm)]
                if existing is not None and not others:
                    self._force_front(int(hwnd), maximize=True)
                    time.sleep(0.12)
                    self._activate_mdi_child(existing)
                    try:
                        self._force_front(existing.NativeWindowHandle, maximize=False)
                    except Exception:
                        pass
                    time.sleep(0.2)
                    self._trusted_open_list = list_name
                    log(f"[页面切换] 目标页面={list_name} 已在工作区打开，直接激活复用（不关闭、不重开；其它页签保留）")
                    return {"via": "existing", "score": 1.0, "x": 0, "y": 0, "rect": ()}
                self._close_inbound_lists(keep=list_name, log=log)
            except Exception:
                pass

        def activate(h):
            # 定位前激活到前台（force_front 内部会最大化 + 置前 + 等待）
            self._force_front(int(h), maximize=True)
            time.sleep(0.08)

        def shot(reason):
            try:
                import log_manager
                return log_manager.capture_failure_shot(
                    batch=list_name, reason=reason, poc_hwnd=hwnd, prefix="入口定位失败",
                    run_id=self.run_id or None)
            except Exception:
                return ""

        # 入口按钮都在『原料管理』Ribbon 页签下；之前切去『存货档案管理』建过档时要先切回来，
        # 否则 OCR/模板匹配找不到入口按钮（会误报三级定位失败）。
        try:
            self._select_ribbon_tab("原料管理", log=log)
        except Exception:
            pass
        # 目标列表已在工作区打开：直接激活复用，禁止关旧/重开
        try:
            existing_now = self._find_non_main_child(list_name)
            if existing_now is not None and list_name in self.INBOUND_LIST_NAMES:
                docs = [nm for _c, _h, nm in self._all_non_main_children()
                        if nm and nm != list_name and not self._is_list_window_title(nm)]
                if not docs:
                    self._force_front(int(hwnd), maximize=True)
                    time.sleep(0.12)
                    self._activate_mdi_child(existing_now)
                    try:
                        self._force_front(existing_now.NativeWindowHandle, maximize=False)
                    except Exception:
                        pass
                    time.sleep(0.25)
                    self._trusted_open_list = list_name
                    log(f"[页面切换] 目标页面={list_name} 已在工作区打开，直接激活复用（不关闭、不重开）")
                    return {"via": "existing", "score": 1.0, "x": 0, "y": 0, "rect": ()}
        except Exception:
            pass

        def notify(name, consec, msg):
            if name not in self.entry_template_warnings:
                self.entry_template_warnings.append(name)

        key = "entry.nav_" + list_name
        t0 = time.time()
        try:
            info = locate_and_click_entry(list_name, hwnd, activate=activate, log=log,
                                          shot=shot, notify=notify)
        except EntryLocateError as e:
            self._last_entry_error = str(e)
            try:
                self.tuner.record(key, time.time() - t0, False)
                self.tuner.remember_locator(key, {"via": "failed", "error": str(e),
                                                  "updated_at": time.strftime("%Y-%m-%d %H:%M:%S")})
            except Exception:
                pass
            raise
        self._last_entry_error = ""
        hit = dict(info)
        hit["rect"] = tuple(hit.get("rect") or ())
        self._last_entry_hit[list_name] = hit
        try:
            self.tuner.record(key, time.time() - t0, True)
            self.tuner.remember_locator(key, {
                "via": hit.get("via"), "score": hit.get("score"),
                "xy": [hit.get("x"), hit.get("y")], "mode": "vision_3level",
                "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            })
        except Exception:
            pass
        time.sleep(0.25)
        return hit

    # ---- 列表页就绪检测（入口按下/选中 + 状态栏 OCR 出现“操作模块:目标列表名” + 中间列表区域加载完成） ----
    _LIST_PAGE_READY = {}          # list_name -> {"ts": 成功就绪时间, "rows": 行数, "hwnd": 句柄}
    _LIST_PAGE_CACHE_LOCK = threading.Lock()
    LIST_PAGE_READY_TTL = 120.0    # 同一次运行内短时间切回可直接复用，不重复查询
    LIST_PAGE_READY_TIMEOUT = 15.0
    LIST_PAGE_READY_RETRIES = 3

    def _list_query_state(self, child):
        """探测列表页查询状态：返回 (query_enabled: True/False/None, busy_text: str)。
        查询按钮不可用或页面出现『正在查询/加载中/请稍候』文字都视为查询未结束。"""
        q_enabled = None
        busy_text = ""

        def walk(x, d=0):
            nonlocal q_enabled, busy_text
            if d > 12 or busy_text:
                return
            try:
                nm = (x.Name or "").strip()
                ct = x.ControlTypeName
                if ct == "ButtonControl" and nm in ("查询", "搜索"):
                    try:
                        en = bool(x.IsEnabled)
                    except Exception:
                        en = True
                    # 同页可能有多个按钮，只要『查询』按钮不可用就判定查询中
                    q_enabled = en if q_enabled is None else (q_enabled and en)
                elif ct in ("TextControl", "PaneControl"):
                    if any(k in nm for k in ("正在查询", "查询中", "正在加载", "加载中", "请稍候")):
                        busy_text = nm
                        return
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(child)
        return q_enabled, busy_text

    def _count_list_rows(self, child) -> int:
        """数列表网格当前行号种类（不复制数据，只判断加载是否稳定）。"""
        rns = set()

        def walk(x, d=0):
            if d > 14:
                return
            try:
                if x.ControlTypeName == "DataItemControl":
                    m = re.match(r"^(.+?)\s*row\s*(\d+)\s*$", (x.Name or "").strip())
                    if m:
                        rns.add(int(m.group(2)))
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(child)
        return len(rns)

    def _list_content_probe(self) -> dict:
        """探测 POC 主窗中间列表区域（不含 Ribbon 顶部与底部状态栏）：
        DevExpress 网格行数（DataItemControl '... row N'）+ 查询按钮状态 + 查询中文字。
        不再依赖 MDI 子窗标题。"""
        res = {"rows": 0, "grid_present": False, "content_present": False,
               "query_enabled": None, "busy_text": "", "detail": ""}
        try:
            import poc_entry_locator as el
            hwnd = int(self.main.NativeWindowHandle)
            win = el.window_screen_rect(hwnd)
            if not win:
                return res
            left, top, right, bottom = win
            h = bottom - top
            ribbon_bottom = top + max(146, int(h * 0.145))
            status_top = bottom - max(34, int(h * 0.045))
            rns = set()
            state = {"grid": False, "q": None, "busy": ""}

            def walk(x, d=0):
                if d > 13:
                    return
                try:
                    ct = x.ControlTypeName
                    nm = (x.Name or "").strip()
                    r = x.BoundingRectangle
                    in_content = False
                    if r and r.bottom > r.top and r.right > r.left:
                        cy = (r.top + r.bottom) / 2.0
                        in_content = (cy > ribbon_bottom and cy < status_top
                                      and r.right > left and r.left < right)
                    if in_content:
                        if ct == "DataItemControl":
                            m = re.match(r"^(.+?)\s*row\s*(\d+)\s*$", nm)
                            if m:
                                rns.add(int(m.group(2)))
                            state["grid"] = True
                        elif ct in ("TableControl", "DataGridControl", "ListControl"):
                            state["grid"] = True
                        try:
                            cls = (x.ClassName or "")
                            if "grid" in cls.lower():
                                state["grid"] = True
                        except Exception:
                            pass
                        if ct == "ButtonControl" and nm in ("查询", "搜索"):
                            try:
                                en = bool(x.IsEnabled)
                            except Exception:
                                en = True
                            state["q"] = en if state["q"] is None else (state["q"] and en)
                        elif ct in ("TextControl", "PaneControl") and not state["busy"]:
                            if any(k in nm for k in ("正在查询", "查询中", "正在加载", "加载中", "请稍候")):
                                state["busy"] = nm
                    for ch in x.GetChildren():
                        walk(ch, d + 1)
                except Exception:
                    pass
            walk(self.main)
            res["rows"] = len(rns)
            res["grid_present"] = bool(state["grid"])
            res["query_enabled"] = state["q"]
            res["busy_text"] = state["busy"]
            res["content_present"] = bool(state["grid"] or rns or state["q"] is not None)
            res["detail"] = (f"rows={len(rns)} grid={state['grid']} query_enabled={state['q']} "
                             f"busy={state['busy']!r}")
            return res
        except Exception as e:
            res["detail"] = f"列表区域探测异常：{type(e).__name__}: {e}"
            return res

    def _list_page_probe(self, list_name: str) -> dict:
        """单次就绪探测（POC 列表页无标题栏，不再看窗口标题）：
          ① 顶部对应入口按钮呈按下/选中状态
          ② 底部状态栏 OCR 出现 “操作模块:<列表名>”
          ③ 中间列表区域加载完成（查询结束 + 行数稳定由上层连续探测确认）
        三者任一不满足即在 reason 里写明。"""
        try:
            hwnd = int(self.main.NativeWindowHandle)
        except Exception:
            hwnd = 0
        base = {"found": False, "title": "", "rows": None, "query_enabled": None,
                "busy_text": "", "reason": "", "entry_pressed": {}, "status": {}, "content": {}}
        if not hwnd or not ctypes.windll.user32.IsWindow(hwnd):
            base["reason"] = "POC 主窗口句柄失效"
            return base
        try:
            import poc_entry_locator as el
        except Exception as e:
            base["reason"] = f"入口定位模块不可用：{e}"
            return base
        hit = (self._last_entry_hit or {}).get(list_name) or {}
        entry_rect = hit.get("rect") or None
        if not entry_rect and list_name == getattr(self, "_trusted_open_list", ""):
            # 该入库列表是刚清理其它列表窗口后作为唯一列表页直接激活的，无需再整窗 OCR 找入口外观
            ep = {"pressed": True, "via": "existing", "score": 1.0,
                  "detail": "目标列表已在工作区打开（其它列表窗口已清理），跳过入口外观 OCR"}
        else:
            try:
                ep = el.entry_pressed_state(list_name, hwnd, entry_rect=entry_rect,
                                            activate=self._activate_poc_main, log=self._ensure_log())
            except Exception as e:
                ep = {"pressed": False, "via": "error", "score": 0.0, "detail": str(e)}
        try:
            st = el.read_status_bar(list_name, hwnd, activate=self._activate_poc_main)
        except Exception as e:
            st = {"ok": False, "text": "", "reason": f"状态栏 OCR 异常：{type(e).__name__}: {e}"}
        cs = self._list_content_probe()
        reasons = []
        if not ep.get("pressed"):
            reasons.append(f"顶部入口未呈按下/选中状态（{ep.get('via')} {ep.get('detail', '')}）")
        if not st.get("ok"):
            reasons.append(st.get("reason") or f"状态栏未出现『操作模块:{list_name}』")
        if cs.get("busy_text"):
            reasons.append(f"列表查询未结束（{cs['busy_text']}）")
        elif cs.get("query_enabled") is False:
            reasons.append("列表查询未结束（查询按钮不可用）")
        elif not cs.get("content_present"):
            reasons.append("中间列表区域未加载（未找到列表网格/查询栏）")
        base.update({
            "found": True,
            "title": (st.get("text") or "")[:120],
            "rows": cs.get("rows"),
            "query_enabled": cs.get("query_enabled"),
            "busy_text": cs.get("busy_text", ""),
            "reason": "；".join(reasons),
            "entry_pressed": ep, "status": st, "content": cs, "hwnd": hwnd,
        })
        return base

    def _wait_list_page_ready(self, list_name: str, timeout: float = None, log=None):
        """在 timeout 内轮询等待列表页就绪：
        先用轻量 UIA 内容探测快速确认「查询结束 + 网格已加载 + 行数连续 3 次一致」，
        再做一次完整探测确认「顶部入口按下/选中 + 状态栏 OCR 出现操作模块:目标列表名」。
        原先每轮都做两次 OCR，单轮 6 秒左右，15 秒内最多跑 2 轮，行数稳定条件永远凑不满 3 轮；
        分开后稳定判断只需 ~1 秒，完整 OCR 校验一次即可。"""
        log = log or (lambda m: None)
        timeout = float(self.LIST_PAGE_READY_TIMEOUT if timeout is None else timeout)
        t0 = time.time()
        last_count = None
        stable = 0
        content_ok = False
        last_reason = "等待页面出现"
        last_info = {}
        last_content = {}
        while time.time() - t0 < timeout:
            if not content_ok:
                try:
                    cs = self._list_content_probe()
                except Exception as e:
                    cs = {"rows": 0, "grid_present": False, "content_present": False,
                          "query_enabled": None, "busy_text": "", "detail": f"探测异常：{type(e).__name__}: {e}"}
                last_content = cs
                busy = cs.get("busy_text")
                if busy:
                    last_reason = f"查询未结束（{busy}）"
                    stable, last_count = 0, None
                elif cs.get("query_enabled") is False:
                    last_reason = "查询未结束（查询按钮不可用）"
                    stable, last_count = 0, None
                elif not cs.get("content_present"):
                    last_reason = "中间列表区域未加载（未找到列表网格/查询栏）"
                    stable, last_count = 0, None
                else:
                    cnt = cs.get("rows")
                    if last_count is not None and cnt == last_count:
                        stable += 1
                    else:
                        stable = 0
                    last_count = cnt
                    if stable >= 1:
                        # 连续 2 次行数一致即视为稳定（22 条等有存量单据的列表同样是就绪状态）
                        content_ok = True
                        continue
                    last_reason = f"行数未稳定（当前 {cnt} 条，连续 {stable + 1} 次一致）"
                time.sleep(0.35)
                continue

            # 内容已稳定：做一次完整就绪探测（入口按下/选中 + 状态栏 OCR + 内容复核）
            try:
                pr = self._list_page_probe(list_name)
            except Exception as e:
                pr = {"found": False, "rows": None, "reason": f"探测异常：{type(e).__name__}: {e}"}
            last_info = pr
            if not pr.get("found"):
                last_reason = pr.get("reason") or "页面未出现"
                content_ok = False
                stable, last_count = 0, None
            elif pr.get("reason"):
                last_reason = pr["reason"]
                cs2 = pr.get("content") or {}
                if cs2.get("busy_text") or cs2.get("query_enabled") is False or not cs2.get("content_present"):
                    content_ok = False
                    stable, last_count = 0, None
                else:
                    # 内容探测已连续 2 次行数一致：入口外观/状态栏 OCR 只作辅助信息，不再循环重试
                    cnt2 = pr.get("rows")
                    return True, "", {"rows": cnt2, "title": pr.get("title", ""),
                                      "elapsed": round(time.time() - t0, 3),
                                      "warning": last_reason,
                                      "entry_pressed": pr.get("entry_pressed") or {},
                                      "status": pr.get("status") or {},
                                      "content": cs2}
            elif pr.get("busy_text"):
                last_reason = f"查询未结束（{pr['busy_text']}）"
                content_ok = False
                stable, last_count = 0, None
            elif pr.get("query_enabled") is False:
                last_reason = "查询未结束（查询按钮不可用）"
                content_ok = False
                stable, last_count = 0, None
            else:
                cnt = pr.get("rows")
                if cnt != last_count:
                    # 完整探测时行数变了：回到快速稳定性轮询
                    content_ok = False
                    last_count = cnt
                    stable = 0
                    last_reason = f"行数未稳定（当前 {cnt} 条，连续 1 次一致）"
                else:
                    return True, "", {"rows": cnt, "title": pr.get("title", ""),
                                      "elapsed": round(time.time() - t0, 3),
                                      "entry_pressed": pr.get("entry_pressed") or {},
                                      "status": pr.get("status") or {},
                                      "content": pr.get("content") or {}}
            time.sleep(0.35)
        return False, last_reason or "就绪检测超时", {
            "rows": last_count, "title": (last_info or {}).get("title", ""),
            "elapsed": round(time.time() - t0, 3),
            "entry_pressed": (last_info or {}).get("entry_pressed") or {},
            "status": (last_info or {}).get("status") or {},
            "content": (last_info or {}).get("content") or last_content}

    def _ensure_log(self):
        """页面就绪日志输出：优先走助手 _log（写界面+日期目录日志），没有时 print。"""
        lg = getattr(self, "page_log", None)
        return lg if callable(lg) else print

    def _invalidate_list_page_cache(self, list_name: str = None):
        try:
            with PocClient._LIST_PAGE_CACHE_LOCK:
                if list_name:
                    PocClient._LIST_PAGE_READY.pop(list_name, None)
                else:
                    PocClient._LIST_PAGE_READY.clear()
        except Exception:
            pass

    def _try_reuse_list_page(self, list_name: str, ttl: float, log=None) -> dict:
        """短时间已成功就绪的列表页：确认 POC 主窗口仍有效且三项就绪判据仍满足
        （入口按下/选中 + 状态栏 OCR + 列表加载完成），激活主窗口即可复用，不重复点击/查询。"""
        log = log or (lambda m: None)
        if ttl <= 0:
            return None
        with PocClient._LIST_PAGE_CACHE_LOCK:
            rec = dict(PocClient._LIST_PAGE_READY.get(list_name) or {})
        if not rec:
            return None
        age = time.time() - float(rec.get("ts") or 0)
        if age < 0 or age > float(ttl):
            return None
        t0 = time.time()
        try:
            hwnd = int(self.main.NativeWindowHandle)
            alive = bool(hwnd) and bool(ctypes.windll.user32.IsWindow(hwnd))
        except Exception:
            alive, hwnd = False, 0
        if not alive:
            return None
        self._activate_poc_main()
        time.sleep(0.05)
        try:
            pr = self._list_page_probe(list_name)
        except Exception:
            return None
        if pr.get("reason") or pr.get("query_enabled") is False or pr.get("busy_text"):
            return None
        elapsed = round(time.time() - t0, 3)
        info = {"ok": True, "list_name": list_name, "reused": True, "attempts": 1,
                "retries": 0, "elapsed": elapsed, "rows": pr.get("rows"),
                "reason": "", "title": pr.get("title", ""), "cache_age": round(age, 1),
                "ttl": ttl, "entry_pressed": pr.get("entry_pressed") or {},
                "status": pr.get("status") or {}, "content": pr.get("content") or {}}
        log(f"[页面切换] 目标页面={list_name} 等待耗时={elapsed:.2f}s 重试次数=0 "
            f"就绪结果=成功（复用 {age:.1f}s 前已就绪页面，跳过重复点击/查询；"
            f"入口按下+状态栏OCR+列表加载均通过）")
        return info

    def ensure_list_page(self, list_name: str, timeout: float = None, retries: int = None,
                         allow_reuse: bool = True, reuse_ttl: float = None,
                         log=None, raise_on_fail: bool = True,
                         sync_date: str = "") -> dict:
        """确保 POC 目标列表页就绪：顶部入口呈按下/选中 + 底部状态栏 OCR 出现“操作模块:目标列表名” + 中间列表加载完成（行数稳定、查询结束）。
        未就绪时自动重新激活 POC、重跑三级定位点击并重试；仍失败抛 ListPageNotReadyError（带 info）。
        sync_date：仅手动执行（开始录入等）时传入助手业务日期——在点击列表【查询】之前先把 SDate/EDate 对齐到该业务日期
        （绝不用系统当天日期覆盖查询条件）；日期同步失败不重试，直接抛错中止。
        每次切换/重试都把 目标页面/等待耗时/重试次数/就绪结果 写入日志。
        allow_reuse=True 时，同一次运行短时间切回已就绪页面直接复用、不重复查询。"""
        log = log or self._ensure_log()
        timeout = float(self.LIST_PAGE_READY_TIMEOUT if timeout is None else timeout)
        retries = int(self.LIST_PAGE_READY_RETRIES if retries is None else retries)
        retries = max(0, retries)
        ttl = float(self.LIST_PAGE_READY_TTL if reuse_ttl is None else reuse_ttl)
        t_all = time.time()
        # 需要同步业务日期时绝不复用旧页面缓存：必须重新确认/写入列表查询日期后再查
        if allow_reuse and ttl > 0 and not sync_date:
            reused = self._try_reuse_list_page(list_name, ttl, log=log)
            if reused is not None:
                return reused
        max_attempts = retries + 1
        last_reason = ""
        retries_done = 0
        last_elapsed = 0.0
        date_sync_failed = False
        for attempt in range(1, max_attempts + 1):
            if attempt > 1:
                retries_done = attempt - 1
            t_att = time.time()
            try:
                # 重试时：目标列表仍在工作区就直接激活复用；只有确实不在才重新打开
                if attempt > 1:
                    existing_retry = self._find_non_main_child(list_name)
                    if existing_retry is None:
                        if list_name in self.INBOUND_LIST_NAMES:
                            self.reopen_inbound_list(list_name, log=log)
                        else:
                            try:
                                if self._find_non_main_child(list_name) is not None:
                                    self._close_mdi_child(list_name)
                            except Exception:
                                pass
                    else:
                        log(f"[页面切换] 目标页面={list_name} 仍未就绪但窗口已在工作区，直接激活复用不重开")
                self._activate_poc_main()
                time.sleep(0.15)
                if sync_date and list_name in self.INBOUND_LIST_NAMES:
                    # 手动录入前只需确保目标列表存在并激活（已打开就复用，不反复关开）
                    self.ensure_list_open_reuse(list_name, log=log)
                    self._activate_poc_main()
                    time.sleep(0.15)
                # 三级视觉定位点击顶部入口（每级先激活 POC；不使用固定坐标/窗口标题）
                self.navigate_to(list_name)
                if sync_date:
                    # 只在用户主动录入时按助手业务日期对齐列表查询日期，且必须在点【查询】之前完成
                    try:
                        import poc_preflight as _pf
                        # 先等列表窗真正出现；没出现时 sync_read_dates 会明确报“列表页未打开”，
                        # 这里按页面未就绪继续重试，绝不回退主窗读日期误判成日期不一致
                        if _pf._find_list_child(self, list_name) is None:
                            _pf._wait_open_child(self, list_name, timeout=8.0)
                        _okd, _msgd = _pf.sync_read_dates(self, [list_name], str(sync_date), log, navigate=False)
                    except Exception as _e_dt:
                        _okd, _msgd = False, f"列表查询日期同步异常：{type(_e_dt).__name__}: {_e_dt}"
                    if not _okd:
                        last_elapsed = round(time.time() - t_att, 3)
                        last_reason = _msgd or "列表查询日期同步失败"
                        if "列表页未打开" in last_reason:
                            log(f"[页面就绪] 目标页面={list_name} 第{attempt}/{max_attempts}次：{last_reason}"
                                "（不误判日期，不熔断；本次按页面未就绪重试重新打开）")
                            continue
                        date_sync_failed = True
                        break
                # 入口点击后给页面一点启动时间，再点一次【查询】刷新（查不到按钮不算失败，由就绪探测判定）
                time.sleep(0.45)
                self._click_list_query(list_name, wait=0.15)
                ok, reason, det = self._wait_list_page_ready(list_name, timeout=timeout, log=log)
                last_elapsed = round(time.time() - t_att, 3)
                if ok:
                    try:
                        main_hwnd = int(self.main.NativeWindowHandle)
                    except Exception:
                        main_hwnd = 0
                    with PocClient._LIST_PAGE_CACHE_LOCK:
                        PocClient._LIST_PAGE_READY[list_name] = {
                            "ts": time.time(), "rows": det.get("rows"),
                            "hwnd": main_hwnd,
                        }
                    hit = (self._last_entry_hit or {}).get(list_name) or {}
                    info = {"ok": True, "list_name": list_name, "reused": False,
                            "attempts": attempt, "retries": retries_done,
                            "elapsed": round(time.time() - t_all, 3),
                            "last_attempt_elapsed": last_elapsed,
                            "rows": det.get("rows"), "title": det.get("title", ""),
                            "reason": "", "timeout": timeout, "ttl": ttl,
                            "entry_via": hit.get("via"), "entry_score": hit.get("score"),
                            "entry_xy": [hit.get("x"), hit.get("y")] if hit else None,
                            "entry_pressed": det.get("entry_pressed") or {},
                            "status": det.get("status") or {},
                            "content": det.get("content") or {}}
                    log(f"[页面切换] 目标页面={list_name} 等待耗时={info['elapsed']:.2f}s "
                        f"重试次数={retries_done} 就绪结果=成功（第{attempt}/{max_attempts}次，行数={det.get('rows')}；"
                        f"入口按下+状态栏OCR+列表加载均通过）")
                    return info
                last_reason = reason
                log(f"[页面就绪] 目标页面={list_name} 第{attempt}/{max_attempts}次未就绪（等待 {last_elapsed:.2f}s）：{reason}")
            except Exception as e:
                last_elapsed = round(time.time() - t_att, 3)
                last_reason = f"{type(e).__name__}: {e}"
                log(f"[页面就绪] 目标页面={list_name} 第{attempt}/{max_attempts}次异常（等待 {last_elapsed:.2f}s）：{last_reason}")
            if attempt < max_attempts:
                log(f"[页面切换] 目标页面={list_name} 未就绪/入口定位失败，自动重新激活 POC 并重跑三级定位点击"
                    f"（自动重新打开该页面并重试，第 {attempt}/{retries} 次重试）…")
                time.sleep(0.4)
        total_elapsed = round(time.time() - t_all, 3)
        info = {"ok": False, "list_name": list_name, "reused": False,
                "attempts": max_attempts if not date_sync_failed else 1,
                "retries": retries_done, "date_sync_failed": bool(date_sync_failed),
                "elapsed": total_elapsed, "reason": last_reason,
                "timeout": timeout, "retries_allowed": retries}
        log(f"[页面切换] 目标页面={list_name} 等待耗时={total_elapsed:.2f}s "
            f"重试次数={retries_done} 就绪结果=失败（{last_reason}）")
        if raise_on_fail:
            if date_sync_failed:
                msg = (f"POC 日期切换失败：{last_reason}。"
                       f"已中止本次方向任务，未录入任何单据（绝不用系统当天日期覆盖查询条件）。")
            else:
                prefix = "出库列表页未就绪" if ("出库" in list_name) else "入库列表页未就绪"
                msg = (f"{prefix}：{list_name}（等待 {timeout:.0f}s × {max_attempts} 次，重试 {retries_done} 次仍失败；"
                       f"原因：{last_reason}）。已中止本次方向的任务，禁止带未打开页面继续执行。")
            raise ListPageNotReadyError(msg, info=info)
        return info

    # ---- 填写出库单基础信息（全部按 UIA AutomationId 操作，不依赖固定屏幕坐标） ----
    # 领用出库单据窗字段：key=(AutomationId, 中文名, 默认值)
    OUT_META_FIELDS = [
        ("warehouse", "tWare", "仓库", "华茂原料仓库-玻璃厂"),
        ("dept", "tDep", "领用部门", "生产部"),
        ("operator", "tUser", "操作人", "玻璃厂生产公用"),
        ("receiver", "tDepStaff", "领用人", "华恒生产部"),
        ("bus_type", "tBusType", "出库类型", "领用出库"),
    ]

    @staticmethod
    def _norm_txt(v) -> str:
        return re.sub(r"\s+", "", str(v or "")).upper()

    def _ctrl_value(self, ctrl) -> str:
        """读 DevExpress 参照/编辑控件当前显示值：优先控件 Name，其次子 TextControl 名称/ValuePattern。"""
        if ctrl is None:
            return ""
        try:
            nm = (ctrl.Name or "").strip()
            if nm:
                return nm
        except Exception:
            pass
        try:
            v = ctrl.GetValuePattern().Value
            if v is not None and str(v).strip():
                return str(v).strip()
        except Exception:
            pass
        try:
            for ch in ctrl.GetChildren():
                nm = (ch.Name or "").strip()
                if nm:
                    return nm
                try:
                    v = ch.GetValuePattern().Value
                    if v is not None and str(v).strip():
                        return str(v).strip()
                except Exception:
                    pass
        except Exception:
            pass
        return ""

    def _doc_ctrl(self, win, aid: str):
        def _locate():
            try:
                c = win.Control(searchDepth=12, AutomationId=aid)
                if c is not None and c.Exists(0.4):
                    return c
            except Exception:
                pass
            return None
        page = self.current_control_page
        try:
            if page and self.doc_hwnd and win is not None and win.NativeWindowHandle == self.doc_hwnd:
                c = self.memory_control(page, f"aid:{aid}", win, _locate)
                if c is not None:
                    return c
        except Exception:
            pass
        return _locate()

    def _click_ctrl_center(self, ctrl, pause: float = 0.25):
        import pyautogui
        r = ctrl.BoundingRectangle
        if r.right <= r.left or r.bottom <= r.top:
            return False
        pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
        time.sleep(pause)
        return True

    def _popup_scroll_down(self, popup) -> bool:
        """在参照弹窗内用其滚动条按钮（下一页/向下一行）翻页；无滚动条返回 False。"""
        btns = []
        def walk(c, d=0):
            if d > 12:
                return
            try:
                if c.ControlTypeName == "ScrollBarControl":
                    for ch in c.GetChildren():
                        if ch.ControlTypeName == "ButtonControl":
                            btns.append(ch)
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(popup)
        for want in ("下一页", "向下一行"):
            for b in btns:
                if (b.Name or "").strip() == want:
                    r = b.BoundingRectangle
                    if r.right > r.left and r.bottom > r.top:
                        if self._click_ctrl_center(b, 0.35):
                            return True
        return False

    def _pick_from_ref_popup(self, popup, keyword: str):
        """在参照弹窗中按名称精确匹配 keyword（搜不到再翻页/清空搜索找），返回目标单元格 rect。"""
        import pyautogui, pyperclip
        kw = self._norm_txt(keyword)
        if not kw or popup is None:
            return None
        edits, search_btn, cancel_btn = [], None, None
        def collect(c, d=0):
            nonlocal search_btn, cancel_btn
            if d > 12:
                return
            try:
                if c.ControlTypeName == "EditControl":
                    r = c.BoundingRectangle
                    if r.right > r.left:
                        edits.append(c)
                nm = (c.Name or "").strip()
                if c.ControlTypeName == "ButtonControl" and nm == "搜索":
                    search_btn = c
                if c.ControlTypeName == "ButtonControl" and nm in ("取消", "关闭"):
                    cancel_btn = c
                for ch in c.GetChildren():
                    collect(ch, d + 1)
            except Exception:
                pass
        collect(popup)
        edit = None
        if edits:
            edits.sort(key=lambda e: -(e.BoundingRectangle.right - e.BoundingRectangle.left))
            edit = edits[0]

        def rows_all_pages(max_pages=20):
            seen = {}
            for pg in range(max_pages):
                rows = self._popup_rows(popup)
                for row in rows:
                    for col, cell in row.items():
                        key = (self._norm_txt(cell.get("value")), cell.get("rect"))
                        if key not in seen:
                            seen[key] = cell
                if not self._popup_scroll_down(popup):
                    break
            return list(seen.values())

        def find_cell(cells):
            exact, partial = [], []
            for cell in cells:
                v = self._norm_txt(cell.get("value"))
                if not v:
                    continue
                if v == kw:
                    exact.append(cell)
                elif kw in v or v in kw:
                    partial.append(cell)
            if exact:
                return exact[0]
            # 子串兜底仅唯一命中时采用，多个候选不乱选
            uniq = {self._norm_txt(c.get("value")): c for c in partial}
            if len(uniq) == 1:
                return partial[0]
            return None

        # 1) 在搜索框输入关键字并点搜索（名称过滤）
        if edit is not None and search_btn is not None:
            try:
                self._click_ctrl_center(edit, 0.2)
                pyautogui.hotkey("ctrl", "a"); time.sleep(0.08)
                pyperclip.copy(keyword); pyautogui.hotkey("ctrl", "v"); time.sleep(0.25)
                self._click_ctrl_center(search_btn, 0.9)
            except Exception:
                pass
            cell = find_cell(rows_all_pages())
            if cell is not None:
                return cell
            # 2) 清空搜索，翻页找全部
            try:
                self._click_ctrl_center(edit, 0.2)
                pyautogui.hotkey("ctrl", "a"); pyautogui.press("delete"); time.sleep(0.15)
                self._click_ctrl_center(search_btn, 0.8)
            except Exception:
                pass
        return find_cell(rows_all_pages(30))

    def _cancel_popup(self, popup):
        if popup is None:
            return
        try:
            btn = popup.ButtonControl(searchDepth=12, Name="取消")
            if btn.Exists(0.3):
                btn.Click(); time.sleep(0.3); return
        except Exception:
            pass
        try:
            import pyautogui
            pyautogui.press("esc"); time.sleep(0.3)
        except Exception:
            pass

    def _pick_ref_field_uia(self, win, aid: str, keyword: str, label: str) -> bool:
        """点参照字段『打开』→ 顶层弹窗按名称选人 → 回读字段确认。"""
        import pyautogui
        for attempt in range(1, 3):
            ctrl = self._doc_ctrl(win, aid)
            if ctrl is None:
                return False
            btn = None
            try:
                for ch in ctrl.GetChildren():
                    if ch.ControlTypeName == "ButtonControl" and ((ch.Name or "").strip() in ("打开", "")):
                        r = ch.BoundingRectangle
                        if r.right > r.left and r.bottom > r.top:
                            btn = ch; break
            except Exception:
                pass
            if btn is None:
                r = ctrl.BoundingRectangle
                pyautogui.click(r.right - 8, (r.top + r.bottom) // 2)
            else:
                self._click_ctrl_center(btn, 0.2)
            if not self._wait_popup(3.0):
                print(f"  [表头] {label} 参照弹窗未弹出（第 {attempt}/2 次）")
                time.sleep(0.4); continue
            popup = self._topmost_popup()
            cell = self._pick_from_ref_popup(popup, keyword)
            if cell is None:
                print(f"  [表头] {label} 参照弹窗里找不到精确匹配『{keyword}』（第 {attempt}/2 次）")
                self._cancel_popup(popup); time.sleep(0.3); continue
            l, t, r, b = cell.get("rect")
            pyautogui.doubleClick((l + r) // 2, (t + b) // 2)
            time.sleep(0.8)
            self._wait_popup_close(1.2)
            cur = self._ctrl_value(self._doc_ctrl(win, aid))
            if self._norm_txt(cur) == self._norm_txt(keyword) or self._norm_txt(keyword) in self._norm_txt(cur):
                try:
                    self.tuner.remember_locator(f"out_header.{aid}", {
                        "via": "uia_automation_id", "aid": aid,
                        "popup_wait": round(self.tuner.get("popup_wait"), 3),
                        "confirmed": True,
                    })
                except Exception:
                    pass
                return True
            print(f"  [表头] {label} 已点选但回读为『{cur}』，重试（第 {attempt}/2 次）")
        return False

    @_tuned_step("header_pick")
    def fill_base_info(self):
        self._t_sleep("header_pick")
        """领用出库表头：仓库/领用部门/操作人/领用人/出库类型 全部用 UIA 定位控件并自动选中；
        配置来自 fixed_outbound（助手设置页可改）。"""
        fixed = (self.full_cfg or {}).get("fixed_outbound", {})
        win = self._doc_win()
        for key, aid, label, default in self.OUT_META_FIELDS:
            value = str(fixed.get(key) or default).strip()
            if not value:
                continue
            ctrl = self._doc_ctrl(win, aid)
            if ctrl is None:
                self.warnings.append(f"未找到表头字段控件 {aid}（{label}），请检查单据窗界面")
                continue
            cur = self._ctrl_value(ctrl)
            if self._norm_txt(cur) == self._norm_txt(value):
                continue
            ok = self._pick_ref_field_uia(win, aid, value, label)
            cur2 = self._ctrl_value(self._doc_ctrl(win, aid))
            if not ok:
                ok = self._norm_txt(cur2) == self._norm_txt(value) or self._norm_txt(value) in self._norm_txt(cur2)
            if not ok:
                msg = (f"「{label}」没选上（配置值：{value}，当前『{cur2 or '空'}』）："
                       f"参照弹窗里搜不到这个值，请在助手设置页改成 POC 参照里的有效名称")
                print("  [警告] " + msg)
                self.warnings.append(msg)
        self._clear_remark()
        self._shot("base_info")

    def validate_outbound_header(self, win=None):
        """保存前表头必填校验。返回 (missing:[字段名], values:{字段:值})。"""
        win = win or self._doc_win()
        missing, values = [], {}
        for key, aid, label, _default in self.OUT_META_FIELDS:
            ctrl = self._doc_ctrl(win, aid)
            val = self._ctrl_value(ctrl).strip()
            values[label] = val
            if not val:
                missing.append(label)
        date_ctrl = self._doc_ctrl(win, "tDate")
        dval = self._ctrl_value(date_ctrl).strip()
        values["日期"] = dval
        if not dval:
            missing.append("日期")
        else:
            m = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", dval)
            dnorm = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else dval
            doc_date = str(getattr(self, "doc_date", "") or "").strip()
            if doc_date and dnorm != doc_date:
                missing.append(f"日期(当前{dnorm}，应为{doc_date})")
        return missing, values

    def _read_ref_field(self, key: str) -> str:
        """兼容旧调用：按字段 key 读当前值（优先 UIA AutomationId）。"""
        try:
            win = self._doc_win()
            aid = {"operator": "tUser", "receiver": "tDepStaff", "dept": "tDep",
                   "warehouse": "tWare", "bus_type": "tBusType"}.get(key)
            if aid:
                c = self._doc_ctrl(win, aid)
                if c is not None:
                    return self._ctrl_value(c)
        except Exception:
            pass
        try:
            ex, ey = self.doc_anc[f"{key}_edit"]
            ctrl = self.ua.ControlFromPoint(ex, ey)
        except Exception:
            return ""
        for _ in range(5):
            if ctrl is None:
                break
            try:
                v = ctrl.GetValuePattern().Value
                if v is not None:
                    return (v or "").strip()
            except Exception:
                pass
            try:
                ctrl = ctrl.GetParentControl()
            except Exception:
                return ""
        return ""

    def _clear_remark(self):
        """兜底清空单据备注，避免参照/搜索时误把关键字粘进备注栏。"""
        import pyautogui
        rx, ry = self.doc_anc.get("remark_edit", (698, 245))
        pyautogui.click(rx, ry); time.sleep(0.2)
        pyautogui.hotkey("ctrl", "a"); time.sleep(0.1)
        pyautogui.press("delete"); time.sleep(0.2)

    def _find_ref_popup(self):
        """找出参照弹窗（顶层独立窗，必须用进程窗口枚举，而不是只在 main 子树里找）。"""
        return self._topmost_popup()

    def _set_ref_field(self, key: str, value: str):
        """参照/下拉字段：优先点『打开』走参照弹窗，搜索关键字后双击匹配行带回；
        弹窗搜不到时关掉弹窗，回退到直接粘贴回车（DevExpress 参照框多数不接受手输）。"""
        import pyautogui, pyperclip
        ox, oy = self.doc_anc[f"{key}_open"]
        # 参照打开按钮：先截屏识别动作文字（打开/选择/…）再点击，位置变了也能找到；识别不到回退锚点
        try:
            hwnd = self._doc_win().NativeWindowHandle
        except Exception:
            hwnd = None
        self._vision_click(["打开", "选择", "参照", "…", "..."], anchor=(ox, oy), hwnd=hwnd,
                           label=f"参照打开_{key}", retries=0, settle=False)
        time.sleep(1.0)
        popup = self._find_ref_popup()
        if popup is not None and self._pick_in_ref_popup(popup, value):
            return
        # 回退：直接粘贴回车
        ex, ey = self.doc_anc[f"{key}_edit"]
        pyautogui.click(ex, ey); time.sleep(0.3)
        pyautogui.hotkey("ctrl", "a"); time.sleep(0.1)
        self._set_clipboard(value)
        pyautogui.hotkey("ctrl", "v"); time.sleep(0.2)
        pyautogui.press("enter"); time.sleep(0.3)

    def _pick_in_ref_popup(self, popup, keyword: str) -> bool:
        """在参照弹窗里搜关键字，双击匹配行带回。成功返回 True。"""
        import pyautogui, pyperclip
        edit, find_btn, cancel_btn = None, None, None

        def collect(c, d=0):
            nonlocal edit, find_btn, cancel_btn
            if d > 12:
                return
            try:
                ct = c.ControlTypeName
                if edit is None and ct == "EditControl":
                    edit = c
                nm = (c.Name or "").strip()
                if ct == "ButtonControl" and nm == "搜索":
                    find_btn = c
                if ct == "ButtonControl" and nm == "取消":
                    cancel_btn = c
                for ch in c.GetChildren():
                    collect(ch, d + 1)
            except Exception:
                pass
        collect(popup)

        def do_search(kw_text):
            if edit is not None and find_btn is not None:
                rr = edit.BoundingRectangle
                pyautogui.click((rr.left + rr.right) // 2, (rr.top + rr.bottom) // 2)
                time.sleep(0.2)
                pyautogui.hotkey("ctrl", "a"); time.sleep(0.1)
                if kw_text:
                    self._set_clipboard(kw_text)
                    pyautogui.hotkey("ctrl", "v"); time.sleep(0.2)
                else:
                    pyautogui.press("delete"); time.sleep(0.1)
                rr = find_btn.BoundingRectangle
                pyautogui.click((rr.left + rr.right) // 2, (rr.top + rr.bottom) // 2)
                time.sleep(1.0)
            elif edit is not None:
                rr = edit.BoundingRectangle
                pyautogui.click((rr.left + rr.right) // 2, (rr.top + rr.bottom) // 2)
                time.sleep(0.2)
                pyautogui.hotkey("ctrl", "a"); time.sleep(0.1)
                if kw_text:
                    self._set_clipboard(kw_text)
                    pyautogui.hotkey("ctrl", "v"); time.sleep(0.2)
                pyautogui.press("enter"); time.sleep(0.8)

        # 先按关键字搜；这类参照多按编号匹配，中文搜不到时清空列全部再按名称匹配
        do_search(keyword)
        rows = self._popup_rows(popup)
        if edit is not None and find_btn is not None and not rows:
            do_search(None)
            rows = self._popup_rows(popup)

        def _norm(v):
            return re.sub(r"\s+", "", str(v or "")).upper()

        target_cell = None
        if rows:
            kw = _norm(keyword)
            stable, fallback = None, None
            for row in rows:
                for cell in row.values():
                    v = _norm(cell.get("value"))
                    if kw and kw in v:
                        if fallback is None:
                            fallback = cell
                        if "稳" in v:
                            stable = cell
                            break
                if stable is not None:
                    break
            target_cell = stable or fallback
            if target_cell is not None:
                l, t, r, b = target_cell["rect"]
                pyautogui.doubleClick((l + r) // 2, (t + b) // 2)
                time.sleep(0.5)
                return True
            # 搜不到匹配行：不再盲选首行（会选错人/厂家），关弹窗交给粘贴回退
            print(f"  [警告] 参照弹窗里没有『{keyword}』，改为直接输入")
        if cancel_btn is not None:
            rr = cancel_btn.BoundingRectangle
            pyautogui.click((rr.left + rr.right) // 2, (rr.top + rr.bottom) // 2)
            time.sleep(0.3)
        return False

    # ---- 读取 POC 原料库存查询结存 ----
    @staticmethod
    def _norm_batch(v) -> str:
        """批号归一化（去空白、转大写）。基类也要有：补平走的是 PocClient，不能只写在子类里。"""
        return re.sub(r"\s+", "", str(v or "")).upper()

    @staticmethod
    def _to_float(v):
        try:
            return float(str(v).replace(",", "").strip())
        except Exception:
            return 0.0

    def _find_child(self, name_contains: str):
        target = None
        def walk(ctrl, depth=0):
            nonlocal target
            if depth > 8 or target:
                return
            try:
                if ctrl.ControlTypeName == "WindowControl" and name_contains in (ctrl.Name or ""):
                    target = ctrl; return
                for ch in ctrl.GetChildren():
                    walk(ch, depth + 1)
            except Exception:
                pass
        walk(self.main)
        return target

    def _find_non_main_child(self, name_contains: str):
        """只在 POC 主窗的子窗里找标题匹配的窗口，排除主窗本身。
        主窗标题会跟着当前页签变成『原料采购入库列表 - POC』，如果不过滤会把主窗当子窗关掉。"""
        try:
            main_h = getattr(self.main, "NativeWindowHandle", 0)
        except Exception:
            main_h = 0
        exact = partial = None

        def walk(c, d=0):
            nonlocal exact, partial
            if d > 8 or exact:
                return
            try:
                h = getattr(c, "NativeWindowHandle", 0)
                is_main = bool(h) and h == main_h
                if not is_main and c.ControlTypeName == "WindowControl":
                    nm = (c.Name or "").strip()
                    if nm == name_contains:
                        exact = c
                        return
                    if partial is None and name_contains and name_contains in nm:
                        partial = c
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        try:
            for ch in self.main.GetChildren():
                walk(ch, 0)
        except Exception:
            pass
        return exact or partial

    def _mdi_child_is_front(self, child) -> bool:
        """判断目标 MDI 子窗是否确实是 MDI 工作区里最前的列表页签（按 Z 序，不受豆包/助手窗口遮挡影响）。"""
        try:
            import win32gui
            import win32con
            hwnd = int(getattr(child, "NativeWindowHandle", 0) or 0)
            if not hwnd:
                return False
            p = win32gui.GetParent(hwnd)
            mdi = 0
            for _ in range(4):
                if not p:
                    break
                if "MDICLIENT" in (win32gui.GetClassName(p) or "").upper():
                    mdi = p
                    break
                p = win32gui.GetParent(p)
            if not mdi:
                return False
            h = win32gui.GetWindow(mdi, win32con.GW_CHILD)
            while h:
                if h == hwnd:
                    return True
                try:
                    if win32gui.IsWindowVisible(h) and self._is_list_window_title(win32gui.GetWindowText(h)):
                        return False
                except Exception:
                    pass
                h = win32gui.GetWindow(h, win32con.GW_HWNDNEXT)
            return False
        except Exception:
            return False

    def _activate_mdi_child(self, child) -> bool:
        """把已打开的 MDI 子窗切到前台（WM_MDIACTIVATE）。自绘页签栏 UIA 不暴露，
        子窗被别的列表盖住时 PrintWindow 截图/点击会落到前台另一个列表上（串表），必须先真正切页签并校验。"""
        try:
            import win32gui
            hwnd = int(getattr(child, "NativeWindowHandle", 0) or 0)
            if not hwnd or not win32gui.IsWindow(hwnd):
                return False
            p = win32gui.GetParent(hwnd)
            mdi = 0
            for _ in range(4):
                if not p:
                    break
                if "MDICLIENT" in (win32gui.GetClassName(p) or "").upper():
                    mdi = p
                    break
                p = win32gui.GetParent(p)
            if not mdi:
                main_h = int(self.main.NativeWindowHandle or 0)
                found = []
                win32gui.EnumChildWindows(
                    main_h,
                    lambda h, _: found.append(h) if "MDICLIENT" in (win32gui.GetClassName(h) or "").upper() else None,
                    None)
                if not found:
                    return False
                mdi = found[0]
            for _attempt in range(2):
                if self._mdi_child_is_front(child):
                    return True
                res = ctypes.c_ulong(0)
                # SMTO_ABORTIFHUNG=0x2，发送 WM_MDIACTIVATE(wParam=目标子窗)
                ctypes.windll.user32.SendMessageTimeoutW(
                    ctypes.c_void_p(int(mdi)), 0x0222, ctypes.c_void_p(int(hwnd)), 0,
                    0x0002, 1500, ctypes.byref(res))
                for _ in range(12):
                    time.sleep(0.08)
                    if self._mdi_child_is_front(child):
                        return True
            return self._mdi_child_is_front(child)
        except Exception:
            return False

    def _close_mdi_child(self, name_contains: str) -> bool:
        """关闭已打开的同名 MDI 子窗（WM_CLOSE），并等待它真正从 UIA 树消失。
        避免刚发完 WM_CLOSE 就重新导航，结果又切回还没关掉的旧页签。"""
        child = self._find_non_main_child(name_contains)
        if child is None:
            return False
        try:
            hwnd = child.NativeWindowHandle
            if hwnd:
                ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE
                for _ in range(12):
                    time.sleep(0.15)
                    if self._find_non_main_child(name_contains) is None:
                        return True
                return True
        except Exception as e:
            print("  关闭旧页签失败:", e)
        return False

    # 入库相关列表：同时开多张时，隐藏页签的日期控件点击会落到前台页签上（日期写不进去），
    # 且多页签会让 UIA 控件树变大、就绪探测变慢；入库前清掉其它列表窗口只留目标。
    INBOUND_LIST_NAMES = ("原料采购入库列表", "原料其它入库列表")
    LIST_WINDOW_EXTRA = ("存货基础资料配置", "我的领用")

    def _invalidate_list_page_cache(self, list_name: str = ""):
        try:
            with PocClient._LIST_PAGE_CACHE_LOCK:
                if list_name:
                    PocClient._LIST_PAGE_READY.pop(list_name, None)
                else:
                    PocClient._LIST_PAGE_READY.clear()
        except Exception:
            pass

    def _known_list_window_names(self) -> set:
        names = set(self.INBOUND_LIST_NAMES) | set(self.LIST_WINDOW_EXTRA)
        try:
            nav = ((self.full_cfg or {}).get("anchors") or {}).get("nav") or {}
            names |= {str(k).strip() for k in (nav.get("icons") or {}).keys() if str(k).strip()}
        except Exception:
            pass
        for nm in (getattr(self, "LIST_NAME", ""),
                   (self.cfg or {}).get("list_window_name", "")):
            if nm:
                names.add(str(nm).strip())
        return names

    def _is_list_window_title(self, nm: str) -> bool:
        nm = str(nm or "").strip()
        if not nm:
            return False
        if nm in self._known_list_window_names():
            return True
        return any(k in nm for k in ("列表", "库存查询", "基础资料配置", "库存明细"))

    def _all_non_main_children(self) -> list:
        """返回主窗下所有 MDI 子窗 [(ctrl, hwnd, name)]，排除主窗本身。"""
        try:
            main_h = getattr(self.main, "NativeWindowHandle", 0)
        except Exception:
            main_h = 0
        out = []

        def walk(c, d=0):
            if d > 8:
                return
            try:
                h = getattr(c, "NativeWindowHandle", 0)
                is_main = bool(h) and h == main_h
                if (not is_main and h and c.ControlTypeName == "WindowControl"):
                    out.append((c, h, (c.Name or "").strip()))
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        try:
            for ch in self.main.GetChildren():
                walk(ch, 0)
        except Exception:
            pass
        return out

    def _close_list_windows(self, keep: str = "", include_keep: bool = False,
                            log=None, label: str = "入库") -> list:
        """关闭 POC 里已打开的列表/查询类窗口（keep 指定保留的目标列表；include_keep=True 连目标旧页也关）。
        只关列表类窗口，不碰未保存单据窗；关闭后清空页面就绪缓存。返回实际关闭的窗口名。"""
        closed = []
        for _ctrl, hwnd, nm in self._all_non_main_children():
            if not self._is_list_window_title(nm):
                continue
            is_keep = bool(keep and (nm == keep or keep in nm))
            if is_keep and not include_keep:
                continue
            try:
                ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE
                for _ in range(12):
                    time.sleep(0.15)
                    if not ctypes.windll.user32.IsWindow(hwnd):
                        break
                closed.append(nm)
                self._invalidate_list_page_cache(nm)
            except Exception:
                pass
        if closed:
            try:
                self._trusted_open_list = ""
            except Exception:
                pass
            self._invalidate_list_page_cache()
            if log:
                if keep and not include_keep:
                    log(f"[入库窗口] 已关闭其他窗口：{'、'.join(closed)}；直接打开『{keep}』")
                else:
                    log(f"[入库窗口] 入库前关闭旧窗口：{'、'.join(closed)}"
                        + (f"；重新打开『{keep}』" if keep else ""))
        return closed

    def _close_inbound_lists(self, keep: str = "", log=None) -> list:
        """兼容旧调用：入库前关闭所有其它列表窗口（keep 指定要保留的目标列表）。"""
        return self._close_list_windows(keep=keep, include_keep=False, log=log, label="入库")

    def reopen_inbound_list(self, list_name: str, log=None):
        """入库前把旧列表窗口（含目标同名旧页、其它列表/查询/基础资料页）全部关掉，
        随后由 navigate_to 直接重新打开目标入库列表的干净页面。"""
        if list_name not in self.INBOUND_LIST_NAMES:
            return []
        try:
            self._trusted_open_list = ""
        except Exception:
            pass
        closed = self._close_list_windows(keep=list_name, include_keep=True, log=None, label="入库")
        self._invalidate_list_page_cache()
        if log:
            log(f"[入库窗口] 入库前关闭旧窗口并重新打开『{list_name}』"
                + (f"（已关闭：{'、'.join(closed)}）" if closed else "（无旧窗口，直接打开）"))
        return closed

    def _close_all_mdi_children(self):
        """关闭主窗下所有 MDI 子窗（列表页/旧单据/残留弹窗），清空工作区，
        避免残留页面占用新增入口导致新单弹不出来。"""
        children = []

        def walk(c, d=0):
            if d > 8:
                return
            try:
                if c.ControlTypeName == "WindowControl" and c.NativeWindowHandle != 0:
                    if c.NativeWindowHandle != self.main.NativeWindowHandle:
                        children.append(c)
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(self.main)
        for ch in children:
            try:
                hwnd = ch.NativeWindowHandle
                if hwnd:
                    ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)
                    time.sleep(0.3)
            except Exception:
                pass
        time.sleep(0.6)
        # 子窗全关后页面就绪缓存失效
        try:
            with PocClient._LIST_PAGE_CACHE_LOCK:
                PocClient._LIST_PAGE_READY.clear()
        except Exception:
            pass
        # 若弹了“是否保存草稿”确认框，选『不保存/否』，避免卡住
        self._discard_confirm_if_any()

    def _close_doc_windows(self):
        """只关闭残留单据窗/弹窗，保留已打开的列表页签（不清空工作区）。
        白名单=配置导航图标里的列表名 + 当前 LIST_NAME；其余 MDI 子窗（单据窗、残留弹窗）关闭。"""
        icons = (self.full_cfg or {}).get("anchors", {}).get("nav", {}).get("icons", {})
        keep = {k for k in icons.keys() if k}
        for k in (getattr(self, "LIST_NAME", None), (self.cfg or {}).get("list_window_name")):
            if k:
                keep.add(k)
        children = []

        def walk(c, d=0):
            if d > 8:
                return
            try:
                if c.ControlTypeName == "WindowControl" and c.NativeWindowHandle != 0:
                    if c.NativeWindowHandle != self.main.NativeWindowHandle:
                        children.append(c)
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(self.main)
        for ch in children:
            name = (ch.Name or "").strip()
            # 页面标题可能带日期/后缀：只要包含任一列表名就保留，避免把预加载好的列表页签关掉
            if any(k == name or (k in name) for k in keep):
                continue  # 保留列表页签
            try:
                hwnd = ch.NativeWindowHandle
                if hwnd:
                    ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)
                    time.sleep(0.3)
            except Exception:
                pass
        time.sleep(0.5)
        self._discard_confirm_if_any()

    def _discard_confirm_if_any(self):
        """关闭未保存草稿时若弹出确认框，点『否/不保存』放弃保存。"""
        import pyautogui
        for label in ("不保存", "否", "放弃"):
            btn = self.main.ButtonControl(searchDepth=12, Name=label)
            if btn.Exists(0.4):
                try:
                    btn.Click(); time.sleep(0.4); return
                except Exception:
                    pass
        # UIA 取不到确认按钮时，兜底按 Esc 放弃
        pyautogui.press("escape"); time.sleep(0.3)


    @staticmethod
    def _find_desc(ctrl, ctype=None, name=None, aid=None, contains=False, depth=12):
        """在 ctrl 子树里找第一个满足类型/名称/AutomationId 条件的控件；找不到返回 None。"""
        hit = None

        def walk(x, d=0):
            nonlocal hit
            if d > depth or hit is not None:
                return
            try:
                if ctype is None or x.ControlTypeName == ctype:
                    nm = x.Name or ""
                    ok_name = True if name is None else ((name in nm) if contains else (nm == name))
                    ok_aid = True if aid is None else (x.AutomationId == aid)
                    if ok_name and ok_aid:
                        hit = x
                        return
                for k in x.GetChildren():
                    walk(k, d + 1)
            except Exception:
                pass
        if ctrl is not None:
            walk(ctrl)
        return hit

    def _stock_child(self):
        """当前『原料库存查询』MDI 子窗；没有返回 None。"""
        return self._find_child("库存查询")

    def _stock_edit_value(self, edit) -> str:
        """读编辑框当前值（优先 ValuePattern，回退 Name）。"""
        if edit is None:
            return ""
        try:
            v = edit.GetValuePattern().Value
            if v is not None:
                return str(v)
        except Exception:
            pass
        return str(getattr(edit, "Name", "") or "")

    def _clear_stock_filter_edit(self, child, aid: str, label: str, log):
        """清空库存查询的某个筛选编辑框（存货分类/存货名称/搜索文本）；清不掉直接报错，绝不带旧条件继续查。"""
        import pyautogui
        edit = self._find_desc(child, "EditControl", aid=aid)
        if edit is None:
            return True
        val = self._stock_edit_value(edit).strip()
        if not val:
            return True
        # 1) 优先 ValuePattern 置空
        try:
            edit.GetValuePattern().SetValue("")
            time.sleep(0.15)
        except Exception:
            pass
        if not self._stock_edit_value(edit).strip():
            log(f"  [筛选复位] 已清空{label}（原值={val!r}）")
            return True
        # 2) 点编辑框右侧的清除按钮(X)
        try:
            r = edit.BoundingRectangle
            y = (r.top + r.bottom) // 2
            for dx in (22, 30, 14):
                x = r.right + dx
                c = self.ua.ControlFromPoint(x, y)
                if c is not None and c.ControlTypeName == "ButtonControl" and not (c.Name or "").strip():
                    pyautogui.click(x, y)
                    time.sleep(0.2)
                    if not self._stock_edit_value(edit).strip():
                        log(f"  [筛选复位] 已清空{label}（原值={val!r}）")
                        return True
        except Exception:
            pass
        # 3) 兜底：点进编辑框 Ctrl+A 删除
        try:
            r = edit.BoundingRectangle
            pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
            time.sleep(0.15)
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.08)
            pyautogui.press("delete")
            time.sleep(0.15)
        except Exception:
            pass
        left = self._stock_edit_value(edit).strip()
        if left:
            raise RuntimeError(f"库存查询筛选条件「{label}」清不掉（当前仍为 {left!r}），"
                               f"请先在 POC 手工清空后再读")
        log(f"  [筛选复位] 已清空{label}（原值={val!r}）")
        return True

    def _ensure_stock_checkbox(self, child, aid: str, want: int, label: str, log):
        """把库存查询复选框（显示零库存 / 按生产日期）复位到指定勾选状态（1 勾选 / 0 取消）。"""
        import pyautogui
        box = self._find_desc(child, "CheckBoxControl", aid=aid)
        if box is None:
            return
        try:
            st = int(box.GetTogglePattern().ToggleState)
        except Exception:
            return
        if st == want:
            return
        r = box.BoundingRectangle
        pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
        time.sleep(0.25)
        try:
            st2 = int(box.GetTogglePattern().ToggleState)
        except Exception:
            st2 = want
        if st2 != want:
            raise RuntimeError(f"库存查询「{label}」复选框状态复位失败，已停止读取")
        log(f"  [筛选复位] 「{label}」已{'勾选' if want else '取消勾选'}")

    def _ensure_stock_warehouse(self, child=None, log=None):
        """校验库存查询『仓库』筛选为玻璃厂仓库；不是就停止读取并明确提示，绝不拿错仓数据比对。"""
        log = log or print
        sq = (self.full_cfg or {}).get("anchors", {}).get("stock_query", {})
        warehouse = sq.get("warehouse", "华茂原料仓库-玻璃厂")
        keyword = sq.get("warehouse_keyword", "玻璃厂")
        child = child or self._stock_child()
        if child is None:
            raise RuntimeError("未打开「原料库存查询」页面")
        edit = self._find_desc(child, "EditControl", aid="tWare")
        cur = self._stock_edit_value(edit).strip()
        if keyword in cur:
            return True
        raise RuntimeError(f"库存查询仓库筛选不是「{warehouse}」（当前={cur or '空'!r}），"
                           f"已停止读取：请先在 POC 里把仓库选为「{warehouse}」再重试")

    def _reset_stock_filters(self, child=None, log=None):
        """读取前把『原料库存查询』筛选条件复位到与导出表同口径：
        仓库=华茂原料仓库-玻璃厂；存货分类/存货名称/搜索文本清空；
        不勾『显示零库存』『按生产日期』（这两项勾了会和导出表口径不一致）。"""
        import pyautogui
        log = log or print
        child = child or self._stock_child()
        if child is None:
            raise RuntimeError("未打开「原料库存查询」页面")
        self._ensure_stock_warehouse(child, log)
        self._clear_stock_filter_edit(child, "tType", "存货分类", log)
        self._clear_stock_filter_edit(child, "tBookS", "存货名称", log)
        self._clear_stock_filter_edit(child, "teFind", "搜索文本", log)
        # 搜索框自带『清除』按钮，文本若还在再点一次保险
        te = self._find_desc(child, "EditControl", aid="teFind")
        if te is not None and self._stock_edit_value(te).strip():
            bt = self._find_desc(child, "ButtonControl", aid="btClear")
            if bt is not None:
                r = bt.BoundingRectangle
                if r.right > r.left:
                    pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                    time.sleep(0.25)
            if self._stock_edit_value(te).strip():
                raise RuntimeError("库存查询搜索框清不掉，已停止读取")
        self._ensure_stock_checkbox(child, "checkStock", 0, "显示零库存", log)
        self._ensure_stock_checkbox(child, "checkByDate", 0, "按生产日期", log)
        return True

    def _read_stock_footer_totals(self, child=None):
        """读库存列表底部『合计栏』的件数/重量汇总（POC 自己算的全表合计，用来校验有没有读全）。
        取不到返回 (None, None)。"""
        child = child or self._stock_child()
        if child is None:
            return None, None
        fp = self._find_desc(child, "CustomControl", name="Footer Panel")
        if fp is None:
            return None, None
        pcs = wt = None
        for k in fp.GetChildren():
            try:
                nm = (k.Name or "").strip()
                if nm not in ("件数", "重量"):
                    continue
                v = None
                try:
                    v = k.GetValuePattern().Value
                except Exception:
                    v = None
                if v is None or str(v).strip() == "":
                    try:
                        v = k.GetLegacyIAccessiblePattern().Value
                    except Exception:
                        v = None
                if v is None or str(v).strip() == "":
                    continue
                num = self._to_float(v)
                if nm == "件数":
                    pcs = num
                else:
                    wt = num
            except Exception:
                continue
        return pcs, wt

    def _read_stock_page(self):
        """读当前可视屏的库存行，返回 [(绝对行号, 批号, 件数, 重量, 全行单元格dict), ...]。

        实测（POC V3.2.3）：DevExpress 网格的 DataItem 名称是『列名 row 绝对行号』，
        行号从 0 起、整个列表连续编号、不随滚动重置（滚一行后首行变 row 1）；
        单元格文本放在 ValuePattern（部分列在 LegacyIAccessible）里。"""
        child = self._stock_child()
        if child is None:
            return []
        panel = self._find_desc(child, "CustomControl", name="数据面板")
        scope = panel or child
        cells = {}

        def collect(ctrl, depth=0):
            if depth > 12:
                return
            try:
                if ctrl.ControlTypeName == "DataItemControl":
                    nm = ctrl.Name or ""
                    if " row " in nm:
                        col, idx = nm.rsplit(" row ", 1)
                        try:
                            idx = int(idx)
                        except Exception:
                            return
                        val = None
                        try:
                            val = ctrl.GetValuePattern().Value
                        except Exception:
                            val = None
                        if val in (None, ""):
                            try:
                                val = ctrl.GetLegacyIAccessiblePattern().Value
                            except Exception:
                                pass
                        cells.setdefault(idx, {})[col] = val
                for ch in ctrl.GetChildren():
                    collect(ch, depth + 1)
            except Exception:
                pass
        collect(scope)
        rows = []
        for idx in sorted(cells):
            r = cells[idx]
            batch = r.get("批号")
            batch = str(batch).strip() if batch is not None else ""
            if not batch:
                continue
            rows.append((idx, batch, self._to_float(r.get("件数")), self._to_float(r.get("重量")), r))
        return rows

    def _stock_scroll_page(self, child=None) -> bool:
        """点库存列表纵向滚动条的『下一页』翻一屏（实测每屏下移约 16 行）。
        已到底（按钮不可见/矩形为空）返回 False。"""
        import pyautogui
        child = child or self._stock_child()
        if child is None:
            return False
        btn = self._find_desc(child, "ButtonControl", name="下一页")
        if btn is None:
            return False
        try:
            r = btn.BoundingRectangle
            if r.right <= r.left or r.bottom <= r.top:
                return False
            pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
            return True
        except Exception:
            return False

    def _stock_go_top(self, child=None) -> None:
        """把焦点切回库存表格并 Ctrl+Home 回到首行（搜索后可能停在原来的滚动位置）。"""
        import pyautogui
        child = child or self._stock_child()
        if child is None:
            return
        panel = self._find_desc(child, "CustomControl", name="数据面板")
        try:
            if panel is not None:
                r = panel.BoundingRectangle
                pyautogui.click(r.left + 120, r.top + 30)
            else:
                child.SetActive()
        except Exception:
            pass
        time.sleep(0.15)
        pyautogui.hotkey("ctrl", "home")
        time.sleep(0.4)

    def _stock_read_once(self, log):
        """执行一次完整库存读取：复位筛选 → 搜索 → 回顶逐屏滚到底 → 汇总校验。
        返回 (stock, info, problems)；problems 为空才算读全。"""
        import pyautogui
        child = self._stock_child()
        if child is None:
            return None, {}, ["未找到「原料库存查询」页面"]
        self._reset_stock_filters(child, log)
        bt = self._find_desc(child, "ButtonControl", aid="btFind")
        if bt is None:
            raise RuntimeError("库存查询页未找到『搜索』按钮")
        r = bt.BoundingRectangle
        pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
        time.sleep(0.8)
        child = self._stock_child() or child
        # 等列表刷新稳定：连续两次读到相同首行（最多约 4 秒）
        last_first = None
        for _ in range(10):
            pg = self._read_stock_page()
            first = pg[0][1] if pg else None
            if pg and first == last_first:
                break
            last_first = first
            time.sleep(0.4)
        foot_pcs, foot_wt = self._read_stock_footer_totals(child)
        # 回到首行：搜索不会把滚动条归零，必须 Ctrl+Home
        self._stock_go_top(child)
        allrows = {}
        prev_sig = None
        stall = 0
        for step in range(80):
            p1 = self._read_stock_page()
            time.sleep(0.18)
            p2 = self._read_stock_page()
            pg = {rr[0]: rr for rr in p1}
            pg.update({rr[0]: rr for rr in p2})
            allrows.update(pg)
            sig = tuple(sorted(pg))
            if not pg or sig == prev_sig:
                stall += 1
            else:
                stall = 0
            prev_sig = sig
            if stall >= 2:
                break
            if not self._stock_scroll_page(child):
                # 『下一页』不见了 = 已滚到底；再读一屏收尾
                time.sleep(0.25)
                for rr in self._read_stock_page():
                    allrows.setdefault(rr[0], rr)
                break
            time.sleep(0.4)

        idxs = sorted(allrows)
        n_rows = len(idxs)
        max_idx = idxs[-1] if idxs else -1
        missing_idx = [i for i in range(max_idx + 1) if i not in allrows] if idxs else []
        sum_pcs = round(sum(rr[2] for rr in allrows.values()), 2)
        sum_wt = round(sum(rr[3] for rr in allrows.values()), 2)
        # 按批号聚合（同批号多等级合成一条，与 read_poc_export 口径一致）；
        # 同时保留逐行档案（品牌/规格/等级/仓库/存货名称），供『表格无此批号』账外批次补全单据字段。
        stock = {}
        for idx in idxs:
            _, batch, pcs, wt, cells = allrows[idx]
            b = batch.strip().upper()
            if b not in stock:
                stock[b] = {"pieces": 0.0, "weight": 0.0, "unit_weight": None, "brand": "",
                            "spec": "", "grade": "", "warehouse": "", "name": "", "rows": []}
            e = stock[b]
            e["pieces"] += pcs
            e["weight"] += wt
            unit = self._to_float(cells.get("单件重"))
            if unit > 0 and e["unit_weight"] is None:
                e["unit_weight"] = round(unit, 2)
            vals = {}
            for key, col in (("brand", "品牌"), ("spec", "规格"), ("grade", "等级"),
                             ("warehouse", "仓库"), ("name", "存货名称")):
                vals[key] = str(cells.get(col) or "").strip()
                if vals[key] and not e[key]:
                    e[key] = vals[key]
            e["rows"].append({
                "batch": b, "pieces": round(pcs, 2), "weight": round(wt, 2),
                "unit_weight": round(unit, 2) if unit > 0 else None,
                **vals,
            })
        for e in stock.values():
            e["pieces"] = round(e["pieces"], 2)
            e["weight"] = round(e["weight"], 2)
            grades = []
            for rr in e["rows"]:
                g = rr.get("grade", "")
                if g and g not in grades:
                    grades.append(g)
            if len(grades) > 1:
                e["grade"] = "/".join(grades)

        info = {"rows": n_rows, "max_idx": max_idx, "missing_idx": len(missing_idx),
                "batches": len(stock), "sum_pieces": sum_pcs, "sum_weight": sum_wt,
                "footer_pieces": foot_pcs, "footer_weight": foot_wt}
        problems = []
        if n_rows == 0:
            problems.append("未读到任何库存行")
        if idxs and idxs[0] != 0:
            problems.append(f"行号不是从 0 开始（首行号={idxs[0]}），可能漏读开头")
        if missing_idx:
            problems.append(f"行号不连续，缺 {len(missing_idx)} 行（如 {missing_idx[:5]}）")
        if foot_pcs is None or foot_wt is None:
            problems.append("未读到列表底部合计（件数/重量），无法确认是否读全")
        else:
            if abs(sum_pcs - foot_pcs) > 0.01:
                problems.append(f"件数合计对不上：读到 {sum_pcs}，列表底部合计 {foot_pcs}")
            tol_w = max(0.05, abs(foot_wt) * 1e-6)
            if abs(sum_wt - foot_wt) > tol_w:
                problems.append(f"重量合计对不上：读到 {sum_wt}，列表底部合计 {foot_wt}")
        return stock, info, problems

    def read_stock(self, retries: int = 3, log=None) -> dict:
        """读取 POC『原料库存查询』全量库存（筛选复位 + 滚动到底 + 合计校验 + 自动重试）。

        每次尝试：关旧页签重进 → 复位筛选（仓库=玻璃厂；清空存货分类/名称/搜索文本；
        取消『显示零库存』『按生产日期』）→ 点【搜索】→ Ctrl+Home 回顶 → 点滚动条『下一页』
        逐屏滚到底（按绝对行号去重）→ 校验行号 0..N 连续无缺、累计件数/重量 == 列表底部合计栏。

        校验不过自动重试（默认 3 次）；仍不完整抛 StockReadIncompleteError（界面据此禁用
        『执行补平』并提示手动导入 POC 导出表）。
        返回 {批号: {"pieces", "weight", "unit_weight", "brand"}}（与 read_poc_export 同结构）。
        """
        log = log or print
        retries = max(1, int(retries))
        last_problems, last_info = [], {}
        self.stock_read_ok = False
        self.stock_read_info = {}
        for attempt in range(1, retries + 1):
            try:
                self._close_mdi_child("库存查询")
                self.navigate_to("原料库存查询")
                t0 = time.time()
                child = None
                for _ in range(40):
                    child = self._stock_child()
                    if child is not None and self._find_desc(child, "ButtonControl", aid="btFind") is not None:
                        break
                    time.sleep(0.25)
                if child is None:
                    raise RuntimeError("未打开「原料库存查询」页面")
                time.sleep(0.5)
                log(f"  [库存读取] 第 {attempt}/{retries} 次：复位筛选→搜索→滚动到底→核对底部合计…")
                stock, info, problems = self._stock_read_once(log)
                info["attempts"] = attempt
                info["elapsed"] = round(time.time() - t0, 1)
                self.stock_read_info = dict(info)
                if not problems:
                    self.stock_read_ok = True
                    log(f"  [库存读取] 第 {attempt} 次成功：{info['rows']} 行 / {info['batches']} 个批号，"
                        f"合计 {info['sum_pieces']} 件 / {info['sum_weight']} kg，"
                        f"与列表底部合计（{info['footer_pieces']} 件 / {info['footer_weight']} kg）一致，"
                        f"耗时 {info['elapsed']}s")
                    return stock
                last_problems, last_info = problems, info
                log(f"  [库存读取] 第 {attempt}/{retries} 次不完整：{'；'.join(problems)}"
                    f"（读到 {info.get('rows', 0)} 行 / {info.get('batches', 0)} 个批号）")
            except StockReadIncompleteError:
                raise
            except Exception as e:
                last_problems = [f"{type(e).__name__}: {e}"]
                last_info = {}
                log(f"  [库存读取] 第 {attempt}/{retries} 次异常：{type(e).__name__}: {e}")
            time.sleep(0.6)

        self.stock_read_ok = False
        info = dict(last_info)
        info["problems"] = list(last_problems)
        info["attempts"] = retries
        self.stock_read_info = info
        msg = (f"POC 库存读取不完整（已自动重试 {retries} 次）：" + "；".join(str(p) for p in last_problems)
               + f"。读到 {info.get('rows', 0)} 行 / {info.get('batches', 0)} 个批号。"
               + "已禁止用该结果做补平：请在 POC『原料库存查询』页点【导出】，"
                 "再点本工具『导入 POC 导出表』手动导入导出表。")
        raise StockReadIncompleteError(msg, info)

    # ---- 单据明细回读（录后自审用）----
    # 剪贴板整行列序：货位 类别 存货名称 规格 批号 等级 品牌 单件重 件数 重量 备注 生产日期
    _DOC_COLS = ["warehouse", "category", "name", "spec", "batch", "grade",
                 "brand", "unit", "pieces", "weight", "remark", "prod_date"]

    def _doc_visible_rows(self) -> dict:
        """枚举单据窗可视明细行，返回 {row_no: {列名: rect}}。"""
        rows = {}
        pat = re.compile(r"^(.+?)\s*row\s*(\d+)\s*$")

        def walk(c, d=0):
            if d > 14:
                return
            try:
                if c.ControlTypeName == "DataItemControl":
                    m = pat.match((c.Name or "").strip())
                    if m:
                        col, rn = m.group(1).strip(), int(m.group(2))
                        rows.setdefault(rn, {})[col] = c.BoundingRectangle
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(self._doc_win())
        return rows

    def _copy_doc_row(self, rect) -> dict:
        """点选中行 → Ctrl+C → 解析剪贴板整行。返回字段 dict，取不到返回 None。"""
        import pyautogui, pyperclip
        pyautogui.click((rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2)
        time.sleep(0.25)
        self._set_clipboard("")
        pyautogui.hotkey("ctrl", "c"); time.sleep(0.35)
        parts = (self._get_clipboard() or "").replace("\r", "").split("\n")
        if len(parts) < 2:
            return None
        data = parts[1].split("\t")
        if len(data) < 10:
            return None
        rec = {}
        for i, key in enumerate(self._DOC_COLS):
            rec[key] = data[i].strip() if i < len(data) else ""
        rec["pieces"] = self._to_float(rec.get("pieces")) or 0.0
        rec["weight"] = self._to_float(rec.get("weight")) or 0.0
        rec["batch"] = (rec.get("batch") or "").upper().strip()
        rec["grade"] = (rec.get("grade") or "").upper().strip()
        return rec

    def read_doc_details(self) -> list:
        """回读单据全部明细（虚拟滚动遍历），返回 [{row, batch, grade, brand, pieces, weight, ...}]。"""
        if not self.doc_hwnd:
            self.doc_hwnd = self._find_child_hwnd("领用出库")
            if not self.doc_hwnd:
                raise RuntimeError("未找到领用出库单据窗")
        details = {}
        prev_max = -1
        stall = 0
        max_stall = 4
        steps = 0
        import pyautogui
        # 先回明细顶部，避免起点在中间屏导致头部行读不到
        visible0 = self._doc_visible_rows()
        if visible0:
            first = min(visible0)
            br = visible0[first].get("批号")
            if br is not None:
                pyautogui.click((br.left + br.right) // 2, (br.top + br.bottom) // 2)
                time.sleep(0.2)
        pyautogui.hotkey("ctrl", "home"); time.sleep(0.5)
        while True:
            visible = self._doc_visible_rows()
            new = 0
            for rn, cols in visible.items():
                if rn in details:
                    continue
                batch_rect = cols.get("批号")
                if batch_rect is None:
                    continue
                rec = self._copy_doc_row(batch_rect)
                if rec and rec["batch"]:
                    rec["row"] = rn
                    rec["qty_rect"] = cols.get("件数")
                    rec["wt_rect"] = cols.get("重量")
                    details[rn] = rec
                    new += 1
            idxs = list(visible)
            cur_max = max(idxs) if idxs else -1
            if cur_max == prev_max:
                stall += 1
            else:
                stall = 0
            prev_max = cur_max
            steps += 1
            if stall >= max_stall or steps > 200:
                break
            # 点末行确保焦点在明细 grid，再下翻一屏
            if visible:
                last = max(visible)
                br = visible[last].get("批号")
                if br is not None:
                    pyautogui.click((br.left + br.right) // 2, (br.top + br.bottom) // 2)
                    time.sleep(0.2)
            pyautogui.press("pagedown"); time.sleep(0.5)
            pyautogui.press("down"); time.sleep(0.2)
        return [details[k] for k in sorted(details)]

    def audit_outbound(self, items: list) -> dict:
        """回读单据明细并与清单逐条核对。

        返回 {
          "doc": [单据回读行],
          "ok": [配对一致],
          "mismatch": [单据有、批号同但件数/重量不符],
          "missing": [清单有、单据缺],
          "extra": [单据有、清单无],
        }
        同批号多条按出现顺序配对。
        """
        doc = self.read_doc_details()

        def norm(v):
            return str(v or "").upper().strip()

        # 清单按批号分组队列
        want = {}
        for it in items:
            want.setdefault(norm(it.get("batch_no")), []).append(it)
        want_used = {k: 0 for k in want}

        ok, mismatch, missing, extra = [], [], [], []
        doc_batches = set()
        for rec in doc:
            b = rec["batch"]
            doc_batches.add(b)
            queue = want.get(b)
            if not queue:
                extra.append({"row": rec["row"], "batch": b, "pieces": rec["pieces"],
                               "weight": rec["weight"], "reason": "清单无此批号"})
                continue
            idx = want_used[b]
            if idx >= len(queue):
                extra.append({"row": rec["row"], "batch": b, "pieces": rec["pieces"],
                              "weight": rec["weight"], "reason": "同批号单据多于清单"})
                continue
            it = queue[idx]
            want_used[b] += 1
            want_pcs = self._to_float(it.get("pieces")) or 0.0
            if abs((rec["pieces"] or 0.0) - want_pcs) > 1e-6:
                mismatch.append({"row": rec["row"], "batch": b, "grade": rec["grade"],
                                 "doc_pieces": rec["pieces"], "want_pieces": want_pcs,
                                 "doc_weight": rec["weight"], "want_weight": it.get("weight"),
                                 "reason": "件数不符"})
            else:
                ok.append({"row": rec["row"], "batch": b, "pieces": rec["pieces"]})

        for b, queue in want.items():
            for i, it in enumerate(queue):
                if want_used[b] <= i:
                    missing.append({"batch": b, "grade": norm(it.get("grade")),
                                    "pieces": it.get("pieces"), "reason": "单据缺此批号"})

        return {"doc": doc, "ok": ok, "mismatch": mismatch,
                "missing": missing, "extra": extra}

    def _fill_qty(self, qx, qy, qty_str):
        """在件数格内单击聚焦→全选→粘贴→回车。单击即可进入编辑态。"""
        import pyautogui
        pyautogui.click(qx, qy); time.sleep(0.35)
        pyautogui.hotkey("ctrl", "a"); time.sleep(0.1)
        self._set_clipboard(qty_str)
        pyautogui.hotkey("ctrl", "v"); time.sleep(0.2)
        pyautogui.press("enter"); time.sleep(0.5)

    def _read_qty_for_batch(self, batch_no, col: str = "件数") -> "float | None":
        """回读可视明细里该批号（同批号取行号最大者）的件数/重量；读不到返回 None。"""
        kw = re.sub(r"\s+", "", str(batch_no or "")).upper()
        if not kw:
            return None
        best_rn, best_qty = None, None
        for rn, cols in self._detail_cells().items():
            bv = cols.get("批号")
            if bv is None:
                continue
            if kw in re.sub(r"\s+", "", str(bv["value"] or "")).upper():
                qc = cols.get(col)
                qv = self._to_float(qc["value"]) if qc else None
                if best_rn is None or rn > best_rn:
                    best_rn, best_qty = rn, qv
        return best_qty

    def _set_cell_qty(self, rect, qty) -> bool:
        """在指定件数格矩形内改填件数。"""
        import pyautogui, pyperclip
        if rect is None:
            return False
        try:
            qty_str = str(int(qty)) if float(qty).is_integer() else str(qty)
        except Exception:
            qty_str = str(qty)
        pyautogui.click((rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2)
        time.sleep(0.3)
        pyautogui.hotkey("ctrl", "a"); time.sleep(0.08)
        self._set_clipboard(qty_str)
        pyautogui.hotkey("ctrl", "v"); time.sleep(0.15)
        pyautogui.press("enter"); time.sleep(0.4)
        return True

    def apply_mismatch_fix(self, mismatches: list) -> int:
        """对件数不符行，按批号回读定位同行件数格并改成清单值。返回成功修正条数。
        批号缺失/多余（行错位）不在此自动修正，需人工删行重录。"""
        if not mismatches:
            return 0
        details = self.read_doc_details()
        fixed = 0
        remaining = list(mismatches)
        for rec in details:
            for i, m in enumerate(remaining):
                if m["batch"] == rec["batch"] and \
                        abs((rec["pieces"] or 0.0) - (m["doc_pieces"] or 0.0)) < 1e-6:
                    if self._set_cell_qty(rec.get("qty_rect"), m["want_pieces"]):
                        fixed += 1
                        print(f"  已修正 {m['batch']}: 件数 {m['doc_pieces']} → {m['want_pieces']}")
                        remaining.pop(i)
                    break
        if remaining:
            print(f"  [警告] {len(remaining)} 条未能自动定位修正，请人工核对")
        return fixed


    # ---- 流程：打开一张直接出库单 ----
    @_tuned_step("open_doc")
    def open_new_outbound(self):
        self._t_sleep("open_doc")
        list_name = self.cfg["list_window_name"]
        # 只关闭残留单据窗/弹窗，保留已打开的列表页签（方向切换预加载的列表页可直接复用）
        self._close_doc_windows()
        # 主窗强制最大化并置前：自绘菜单/工具栏只在前台无遮挡时点击才命中
        self._force_front(self.main.NativeWindowHandle, maximize=True)
        # 强校验：列表页就绪（顶部入口按下/选中 + 状态栏 OCR “操作模块:列表名” + 列表加载完成）后才允许开单；
        # 未就绪自动重开并重试，仍失败抛 ListPageNotReadyError，绝不带未打开页面继续
        self.ensure_list_page(list_name, timeout=self.LIST_PAGE_READY_TIMEOUT,
                              retries=self.LIST_PAGE_READY_RETRIES, allow_reuse=True,
                              log=self._ensure_log(), raise_on_fail=True)
        # 列表页可能没有标题栏：优先取 MDI 子窗，取不到就用 POC 主窗口（UIA 在中间内容区找新增/查询）
        child = self._find_mdi_child(list_name) or self.main
        if child is None:
            raise ListPageNotReadyError(f"POC 主窗口未就绪：出库列表页未就绪",
                                        info={"list_name": list_name, "ok": False, "reason": "主窗口未找到"})
        self._force_front(child.NativeWindowHandle, maximize=False)
        time.sleep(0.3)

        # 列表新增 → 圆形菜单直接出库，失败重试两轮。
        # 注意：菜单是自绘 overlay，弹出后不要再切换/前置窗口，否则会被判外部点击关闭。
        import pyautogui
        self.doc_hwnd = None
        for attempt in range(2):
            self._force_front(child.NativeWindowHandle, maximize=False)
            time.sleep(0.2)
            self._click_btn_in(child, "新增")
            time.sleep(1.2)
            # 菜单弹出后保持当前前台，不再 force_front；截屏识别「直接出库」菜单项后点击，位置变了也能找到
            x, y = self.anc["menu_direct"]
            self._vision_click(["直接出库", "直接 出库"], anchor=(x, y),
                               label="直接出库菜单", retries=1, pre_hover=True, settle=False)
            time.sleep(1.5)
            self.doc_hwnd = self._find_child_hwnd("领用出库")
            if self.doc_hwnd:
                break
            print("  [警告] 单据窗未弹出，重试开窗")
        if not self.doc_hwnd:
            raise RuntimeError("未弹出『领用出库』单据窗")
        self._force_front(self.doc_hwnd, maximize=False)
        time.sleep(0.3)
        # 填写基础信息：领用部门 / 操作人 / 领用人（UIA AutomationId 自动选，缺项会在保存前拦截）
        self.fill_base_info()
        # 领用出库单日期默认跟随 POC 当天日期，必须强制写成业务日期并回读断言，否则保存前表头校验必失败
        self._ensure_outbound_date()
        self._outbound_require_review = True
        self._outbound_review_ok = False
        try:
            _c, _t, _raw = self._make_grid(print).record_count()
            self._outbound_total = int(_t or 0)
            print(f"  [明细] 新单初始记录数：{self._outbound_total}")
        except Exception as e:
            self._outbound_total = 0
            print(f"  [明细] 读取初始记录数失败（按 0 计）：{type(e).__name__}: {e}")
        self._shot("doc_open")

    def _ensure_outbound_date(self):
        """领用出库单开单后立刻把『日期』(tDate) 写成业务日期并回读断言；
        不一致/设置失败直接抛错中止本单，不再等到保存前才因表头日期不符失败。"""
        date = str(getattr(self, "doc_date", "") or "").strip()
        if not date or not getattr(self, "doc_hwnd", None):
            return ""
        import poc_preflight as pf
        log = self._ensure_log()
        try:
            self._force_front(self.doc_hwnd, maximize=False)
            time.sleep(0.15)
        except Exception:
            pass
        got = pf.ensure_doc_date(self, self.doc_hwnd, date, log)
        try:
            self._shot("doc_date")
        except Exception:
            pass
        return got

    def _doc_win(self):
        return self.ua.ControlFromHandle(self.doc_hwnd)

    # ==================== 明细网格统一读写（UIA 定位 + 键盘填格 + OCR 记录计数） ====================
    @staticmethod
    def _fmt_qty(v) -> str:
        f = PocClient._to_float(v) or 0.0
        return str(int(round(f))) if abs(f - round(f)) < 1e-6 else f"{f:.2f}"

    @staticmethod
    def _fmt_weight(v) -> str:
        return f"{(PocClient._to_float(v) or 0.0):.2f}"

    def _make_grid(self, log=None, win=None):
        from poc_docgrid import DocGrid
        grid = DocGrid(win if win is not None else self._doc_win(), log=log or print,
                       get_clipboard=self._get_clipboard, set_clipboard=self._set_clipboard)
        try:
            # 稳定控件定位方式记入本地配置（下次复用，减少重复识别；不影响任何校验节奏）
            self.tuner.remember_locator("out_grid", {
                "via": "uia_automation_id+rect", "aid": "gridControlOut",
                "popup_wait": round(self.tuner.get("popup_wait"), 3),
            })
        except Exception:
            pass
        return grid

    @staticmethod
    def _row_col(row: dict, *names) -> str:
        for n in names:
            if n in row:
                return str(row.get(n) or "").strip()
        # 前缀模糊匹配列名
        for n in names:
            for k, v in (row or {}).items():
                if str(k).startswith(n):
                    return str(v or "").strip()
        return ""

    def _row_spec_note(self, row: dict, item: dict) -> str:
        """规格仅作提示：POC 主数据规格写法可能与 Excel 清单略有差异（如清单 55t/24f / POC 55dt/24f），
        批号+等级一致时以 POC 实际带出的规格为准，不因写法差异阻断录入。"""
        rspec = self._norm(self._row_col(row, "规格"))
        wspec = self._norm(item.get("spec"))
        if wspec and rspec and rspec != wspec:
            return f"规格 单据={self._row_col(row, '规格')} 清单={item.get('spec')}（按 POC 主数据）"
        return ""

    def _row_identity_problems(self, row: dict, item: dict) -> list:
        """行身份核对：以批号（唯一键）+ 等级（区分同批号不同等级）为准；规格写法差异只提示不阻断。"""
        probs = []
        rb = self._norm_batch(self._row_col(row, "批号", "批次"))
        wb = self._norm_batch(item.get("batch_no"))
        if rb != wb:
            probs.append(f"批号 单据={rb or '空'} 清单={wb}")
        rgrade = self._row_col(row, "等级")
        wgrade = str(item.get("grade") or "").strip()
        if wgrade and self._norm(rgrade) != self._norm(wgrade) and not self._grade_eq(rgrade, wgrade):
            probs.append(f"等级 单据={rgrade or '空'} 清单={wgrade}")
        return probs

    def _row_amount_problems(self, row: dict, item: dict) -> list:
        probs = []
        want_p = self._to_float(item.get("pieces")) or 0.0
        want_w = self._to_float(item.get("weight")) or 0.0
        got_p = self._to_float(self._row_col(row, "件数"))
        got_w = self._to_float(self._row_col(row, "重量"))
        tol_p = 0.011
        tol_w = 0.011
        if got_p is None or abs(got_p - want_p) > tol_p:
            probs.append(f"件数 单据={self._row_col(row, '件数') or '空'} 清单={self._fmt_qty(want_p)}")
        if got_w is None or abs(got_w - want_w) > tol_w:
            probs.append(f"重量 单据={self._row_col(row, '重量') or '空'} 清单={self._fmt_weight(want_w)}")
        return probs

    def _row_all_problems(self, row: dict, item: dict) -> list:
        return self._row_identity_problems(row, item) + self._row_amount_problems(row, item)

    def _locate_bottom_target(self, grid, item: dict):
        """滚到表格底部，在可见行中从下往上找批号+规格+等级匹配的行，返回 (vis_idx, row_values)。
        新增行永远在表格末尾，因此优先取最靠下匹配行，绝不按固定行号/坐标。"""
        grid.scroll_to_bottom()
        vis = grid.visible_rows()
        wb = self._norm_batch(item.get("batch_no"))
        for idx in range(len(vis) - 1, -1, -1):
            vals = grid.row_values(vis[idx])
            if self._norm_batch(self._row_col(vals, "批号", "批次")) != wb:
                continue
            if self._row_identity_problems(vals, item):
                continue
            return idx, vals
        return None, (grid.row_values(vis[-1]) if vis else {})

    def fill_current_last_row(self, item: dict, line_no: int, log=print,
                              weight_only: bool = False, fixed_weight: bool = False,
                              kind: str = "outbound", win=None) -> dict:
        """填当前单据最后一行（新增后已确认计数+1）的件数/重量，并逐格回读；
        批号/规格/等级/件数/重量任一不符即重填该行并记录『第 X 行回读不符，已重填』。"""
        grid = self._make_grid(log, win=win)
        self._force_front(win.NativeWindowHandle if win is not None else self.doc_hwnd, maximize=False)
        want_p = self._to_float(item.get("pieces")) or 0.0
        want_w = self._to_float(item.get("weight")) or 0.0
        last_probs = []
        for attempt in range(1, 4):
            idx, vals = self._locate_bottom_target(grid, item)
            if idx is None:
                # 底行不是目标行：可能是串行/新增未落到末尾，不写别的行
                log(f"  第 {line_no} 行回读不符（新增后表格底行不是目标批号：底行批号="
                    f"{self._row_col(vals, '批号', '批次') or '空'}，清单={item.get('batch_no')}），已重填")
                time.sleep(0.4)
                continue
            if attempt > 1:
                # 重填前先确认底行身份，仍不匹配则不动
                pass
            if weight_only:
                # 件数 0 的重量调减：件数保持系统带入的 0，只写重量
                got_p = self._to_float(self._row_col(vals, "件数"))
                if got_p is None or abs(got_p) > 0.011:
                    grid.write_cell(idx, "件数", "0")
            else:
                grid.write_cell(idx, "件数", self._fmt_qty(want_p))
            vis = grid.visible_rows()
            idx2, vals2 = idx, grid.row_values(vis[idx]) if idx < len(vis) else {}
            # 件数写完后，重量若与清单不符就写清单重量（POC 能手工改重量）
            got_w = self._to_float(self._row_col(vals2, "重量"))
            if got_w is None or abs(got_w - want_w) > 0.011:
                grid.write_cell(idx2, "重量", self._fmt_weight(want_w))
            # 写完后可能重算/滚动，重新定位底行再回读
            vis = grid.visible_rows()
            if idx2 >= len(vis):
                idx2, _ = self._locate_bottom_target(grid, item)
                vis = grid.visible_rows()
            vals3 = grid.row_values(vis[idx2]) if (idx2 is not None and idx2 < len(vis)) else {}
            probs = self._row_all_problems(vals3, item)
            if not probs:
                _sn = self._row_spec_note(vals3, item)
                if _sn:
                    log(f"  ℹ 第 {line_no} 行{_sn}")
                log(f"  第 {line_no} 行回读一致 ✔ 批号={self._row_col(vals3, '批号')} "
                    f"规格={self._row_col(vals3, '规格')} 等级={self._row_col(vals3, '等级')} "
                    f"件数={self._row_col(vals3, '件数')} 重量={self._row_col(vals3, '重量')}")
                return vals3
            last_probs = probs
            log(f"  第 {line_no} 行回读不符（{'；'.join(probs)}），已重填"
                + (f"（第 {attempt}/3 次）" if attempt < 3 else "（已达 3 次）"))
            time.sleep(0.35)
        raise RuntimeError(f"第 {line_no} 行回读仍不符（{'；'.join(last_probs)}），已停止且禁止保存")

    def _last_cell_rect(self, win, col_name: str):
        """在单据明细里找指定列、行号最大的单元格矩形（虚拟滚动下取可视末行）。
        DevExpress 明细单元格为 DataItemControl，Name 形如『件数 row 6』。
        取不到返回 None，调用方回退到固定坐标。"""
        best = None  # (row, rect)
        pat = re.compile(r"^(.+?)\s*row\s*(\d+)\s*$")

        def walk(c, d=0):
            nonlocal best
            if d > 14:
                return
            try:
                if c.ControlTypeName == "DataItemControl":
                    m = pat.match((c.Name or "").strip())
                    if m and m.group(1).strip() == col_name:
                        rn = int(m.group(2))
                        if best is None or rn > best[0]:
                            best = (rn, c.BoundingRectangle)
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(win)
        if best and (best[1].bottom - best[1].top) > 0:
            return best[1]
        return None

    def _detail_cells(self, win=None) -> dict:
        """枚举单据可视明细行，返回 {row: {col: {"value", "rect"}}}。"""
        cells = {}
        pat = re.compile(r"^(.+?)\s*row\s*(\d+)\s*$")

        def walk(c, d=0):
            if d > 14:
                return
            try:
                if c.ControlTypeName == "DataItemControl":
                    m = pat.match((c.Name or "").strip())
                    if m:
                        col, rn = m.group(1).strip(), int(m.group(2))
                        # 出库单明细列名是【批号】，入库单是【批次】，统一成「批号」便于回读
                        if col == "批次":
                            col = "批号"
                        val = None
                        try:
                            val = c.GetValuePattern().Value
                        except Exception:
                            val = None
                        cells.setdefault(rn, {})[col] = {"value": val, "rect": c.BoundingRectangle, "control": c}
                for ch in c.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(win if win is not None else self._doc_win())
        return cells

    def _outbound_slot_name(self) -> str:
        """出库/补平明细行的统一货位：优先 fixed_outbound.slot，其次 inbound_warehouse，默认玻璃厂。"""
        fc = self.full_cfg or {}
        return str(((fc.get("fixed_outbound") or {}).get("slot"))
                   or fc.get("inbound_warehouse")
                   or "华茂原料仓库-玻璃厂").strip()

    def _row_slot_problems(self, row: dict, item: dict) -> list:
        """回读/复核用：货位必须已选成统一货位（空货位 POC 审核会被拦）。"""
        want = self._outbound_slot_name()
        if not want:
            return []
        got = self._row_col(row, "货位")
        if want in got:
            return []
        return [f"货位 单据={got or '空'} 期望={want}"]

    def _read_in_weight(self, batch_no: str):
        """按明细批号回读重量（采购/调拨/补平共用）。"""
        kw = re.sub(r"\s+", "", str(batch_no or "")).upper()
        if not kw:
            return None
        for rn, cols in self._detail_cells().items():
            bv = cols.get("批号") or cols.get("批次")
            if bv is None:
                continue
            if kw in re.sub(r"\s+", "", str(bv["value"] or "")).upper():
                wv = cols.get("重量")
                if wv is not None:
                    return self._to_float(wv["value"])
        return None

    def _find_batch_row_rect(self, batch_no: str):
        """按批号定位刚带回的新行，返回该行批号格矩形（取其 Y 作为行定位）；
        同批号取行号最大者。找不到返回 None。件数列 X 由调用方用固定列坐标对齐，
        避免虚拟滚动下 UIA『件数』格行号与批号行错位导致件数填到邻行。"""
        kw = re.sub(r"\s+", "", str(batch_no or "")).upper()
        if not kw:
            return None
        best = None
        for rn, cols in self._detail_cells().items():
            bv = cols.get("批号")
            if bv is None:
                continue
            if kw in re.sub(r"\s+", "", str(bv["value"] or "")).upper():
                br = bv["rect"]
                if br.bottom - br.top > 0:
                    if best is None or rn > best[0]:
                        best = (rn, br)
        return best[1] if best else None

    # ---- 录入一条 ----
    def _qty_rect_for_batch(self, batch: str):
        """按批号在单据明细里找同一行的『件数』格矩形（不同单据窗宽度不同，固定 X 会落到窗外）。"""
        try:
            cells = self._detail_cells()
        except Exception:
            return None
        want = re.sub(r"\s+", "", str(batch or "")).upper()
        for _rn, cols in cells.items():
            q = cols.get("件数", {}).get("rect")
            if q is None:
                continue
            b = re.sub(r"\s+", "", str(cols.get("批号", {}).get("value") or "")).upper()
            if want and b != want:
                continue
            if getattr(q, "bottom", 0) - getattr(q, "top", 0) <= 0:
                continue
            return q
        return None

    def _pick_stock_row(self, dlg, item: dict):
        """在存货查询窗的可见行里定位目标行，返回该行『数量』格矩形。

        判定顺序（绝不按首行盲选）：
        1) 批号相同 + 等级相同 → 命中即用；
        2) 批号相同但等级对不上 → 用「数量接近清单重量」筛，差太多（>50%）直接判不中；
        3) 都不中返回 None，交给上层告警 / 人工处理。
        """
        def _norm(v):
            return re.sub(r"\s+", "", str(v or "")).upper()

        def _numbers(row):
            out = []
            for col, cell in row.items():
                c = (col or "").strip()
                if any(k in c for k in ("可用重量", "可用数量", "数量", "重量", "单箱重")):
                    v = self._to_float(cell.get("value"))
                    if v > 0:
                        out.append(v)
            return out

        want_batch = _norm(item.get("batch_no"))
        want_grade = _norm(item.get("grade"))
        want_weight = self._to_float(item.get("weight"))
        try:
            rows = self._popup_rows(dlg)
        except Exception:
            return None
        if not rows:
            return None

        cands = []
        for row in rows:      # _popup_rows 返回按行序的 list[dict]
            batch = grade = qty_rect = None
            for col, cell in row.items():
                c = (col or "").strip()
                if "批次" in c or "批号" in c:
                    batch = cell.get("value")
                elif "等级" in c:
                    grade = cell.get("value")
                if c == "数量":
                    qty_rect = cell.get("rect")
            if qty_rect is None:
                continue
            if want_batch and _norm(batch) != want_batch:
                continue
            cands.append({"grade": _norm(grade), "rect": qty_rect,
                          "nums": _numbers(row), "raw_grade": grade})
        if not cands:
            return None

        # 1) 批号相同 → 等级必须相同（清单等级与 POC 等级同等比较），对不上就不选
        if want_grade:
            same = [c for c in cands if c["grade"] == want_grade]
            if not same:
                self.warnings.append(
                    f"批号 {item.get('batch_no')} 在 POC 里没有等级为「{item.get('grade')}」的行"
                    f"（POC 现有：{'、'.join(c['raw_grade'] or '空' for c in cands)}），本条未自动录入，请手工补")
                return None
            cands = same
        if len(cands) == 1:
            return cands[0]["rect"]

        # 2) 同批同等级仍有多行（少见）：用数量接近度挑，差太多说明不是这一行
        if want_weight > 0:
            scored = []
            for c in cands:
                if not c["nums"]:
                    continue
                best = min(abs(v - want_weight) / want_weight for v in c["nums"])
                scored.append((best, c))
            if scored:
                scored.sort(key=lambda x: x[0])
                ratio, best_c = scored[0]
                if ratio > 0.6:
                    self.warnings.append(
                        f"批号 {item.get('batch_no')}（等级 {item.get('grade')}）POC 里多行都对不上数量"
                        f"（最近一行差 {ratio*100:.0f}%），本条未自动录入，请手工补")
                    return None
                if ratio > 0.15:
                    self.warnings.append(
                        f"批号 {item.get('batch_no')}（等级 {item.get('grade')}）选中的行数量与清单"
                        f"相差约 {ratio*100:.0f}%，已按最接近的选，请复核")
                return best_c["rect"]

        self.warnings.append(
            f"批号 {item.get('batch_no')}（等级 {item.get('grade')}）在 POC 里有多行且无法用数量区分，"
            f"本条未自动录入，请手工补")
        return None

    def _auto_create_item(self, item: dict, dlg):
        """批号在 POC 里搜不到时：关掉查询弹窗 → 自动新建存货档案 → 重开查询弹窗。
        出库流程（基类）没有建档能力时，只记人工提示并跳过，不抛异常中断整单。"""
        import pyautogui
        batch = str(item.get("batch_no") or "")
        creator = getattr(self, "add_item_detail", None)
        if creator is None:
            self.warnings.append(
                f"批号 {batch} 在 POC 存货查询窗里找不到，当前流程不支持自动建档，本条请手工录入")
            print(f"  [跳过] 批号 {batch} 查不到，且无自动建档能力，留人工")
            return None
        try:
            dlg.GetWindowPattern().Close()
        except Exception:
            pyautogui.press("esc")
        time.sleep(0.6)
        res = creator(item)
        print(f"  [自动建档案] {batch}: {res.get('msg')}")
        if not res.get("ok"):
            self.warnings.append(
                f"批号 {batch} 在 POC 里没有存货档案，自动新建失败（{res.get('msg')}），本条请手工录入")
            return None
        for attempt in range(3):
            self._force_front(self.doc_hwnd, maximize=False)
            self._click_btn_in(self._doc_win(), "新增")
            time.sleep(1.6)
            h = find_window_by_title("查询")
            if h:
                return h
            self._force_front(self.doc_hwnd, maximize=False)
            time.sleep(0.4)
        self.warnings.append(
            f"批号 {batch} 已新建存货档案，但存货明细弹窗没重新打开，请手工录入本条")
        return None

    def _find_search_box(self, dlg):
        """在『查询』窗里定位底部「输入搜索文本」框和它右侧的『搜索』按钮。"""
        edits = []

        def walk(x):
            try:
                if x.ControlTypeName == "EditControl":
                    r = x.BoundingRectangle
                    if r.right - r.left >= 200:
                        edits.append(r)
                for c in x.GetChildren():
                    walk(c)
            except Exception:
                pass

        walk(dlg)
        if not edits:
            return None, None
        edits.sort(key=lambda r: (-r.top, -r.right))
        box = edits[0]
        midy = (box.top + box.bottom) // 2
        btns = []

        def walkb(x):
            try:
                if x.ControlTypeName == "ButtonControl":
                    r = x.BoundingRectangle
                    if r.right > r.left and abs((r.top + r.bottom) // 2 - midy) < 24 \
                            and r.left > box.right - 10:
                        btns.append(r)
                for c in x.GetChildren():
                    walkb(c)
            except Exception:
                pass

        walkb(dlg)
        btns.sort(key=lambda r: r.left)
        return box, (btns[0] if btns else None)

    def _search_by_batch(self, dlg, batch: str):
        """把批号粘进搜索框点『搜索』，返回筛选后的行；找不到搜索框返回 None。"""
        import pyautogui, pyperclip
        box, btn = self._find_search_box(dlg)
        if box is None:
            return None
        pyautogui.click((box.left + box.right) // 2, (box.top + box.bottom) // 2)
        time.sleep(0.2)
        pyautogui.hotkey("ctrl", "a")
        pyperclip.copy(str(batch or ""))
        pyautogui.hotkey("ctrl", "v")
        time.sleep(0.3)
        if btn is not None:
            pyautogui.click((btn.left + btn.right) // 2, (btn.top + btn.bottom) // 2)
        else:
            pyautogui.press("enter")
        time.sleep(1.8)
        return self._popup_rows(dlg) or []

    def _locate_stock_row(self, dlg, item: dict, pages: int = 6):
        """在存货查询窗里按「批次+等级」找行：先扫当前可见页，找不到就翻页继续扫。"""
        import pyautogui
        rect = self._pick_stock_row(dlg, item)
        if rect is not None:
            return rect
        # 列表长了会虚拟滚动：聚焦网格后用 PageDown 翻页，再扫一次
        try:
            rows = self._popup_rows(dlg)
            if not rows:
                return None
            any_rect = None
            for cell in rows[0].values():
                if cell.get("rect") is not None:
                    any_rect = cell["rect"]
                    break
            if any_rect is None:
                return None
            pyautogui.click((any_rect[0] + any_rect[2]) // 2,
                            (any_rect[1] + any_rect[3]) // 2)
            time.sleep(0.3)
        except Exception:
            return None
        seen = set()
        for _ in range(pages):
            pyautogui.press("pagedown"); time.sleep(0.7)
            try:
                rows = self._popup_rows(dlg)
            except Exception:
                break
            sig = str(rows[0].get("批次", {}).get("value")) if rows and "批次" in rows[0] else str(len(rows))
            if sig in seen:
                break
            seen.add(sig)
            rect = self._pick_stock_row(dlg, item)
            if rect is not None:
                return rect
        return None

    @_tuned_step("enter_row")
    def enter_one(self, item: dict, line_no: int):
        self._t_sleep("cell_fill")
        import pyautogui, pyperclip
        rt = self.cfg

        # 主窗若被还原成窗口化，坐标锚点会偏移；先最大化再录入
        self._ensure_main_maximized()
        # 每次录入前把单据窗强制置前，避免被豆包/WPS 等遮挡窗压住后点击落空
        self._force_front(self.doc_hwnd, maximize=False)

        # 1) 单据窗点出库区【新增】，弹出存货明细窗；开窗失败则置前后重试一次
        dlg_hwnd = None
        for attempt in range(2):
            self._click_btn_in(self._doc_win(), "新增")
            time.sleep(1.5)
            dlg_hwnd = find_window_by_title("查询")
            if dlg_hwnd:
                break
            self._force_front(self.doc_hwnd, maximize=False)
            time.sleep(0.5)
        if not dlg_hwnd:
            raise RuntimeError(f"第{line_no}条：未弹出存货明细窗")
        dlg = self.ua.ControlFromHandle(dlg_hwnd)
        self._force_front(dlg_hwnd, maximize=False)
        dlg.SetActive(); time.sleep(0.3)

        # 2) 先用列表顶部的「输入搜索文本 + 搜索」按批号精确筛（实测有效、且能筛出
        #    可见区外/0 库存的批次）；搜不到再勾『显示0库存』重搜一次。
        want = re.sub(r"\s+", "", str(item.get("batch_no") or "")).upper()
        check_x = self.anc["dlg_row_check"][0]
        row_rect = None
        hit = []
        for attempt in range(2):
            rows = self._search_by_batch(dlg, item["batch_no"])
            if rows is None:            # 没找到搜索框，退回逐行扫描
                break
            hit = [r for r in rows if re.sub(r"\s+", "", str(
                r.get("批次", {}).get("value") or "")).upper() == want]
            print(f"  [查询] 批号 {item['batch_no']} → {len(rows)} 行，命中 {len(hit)}")
            if hit:
                break
            if attempt == 0 and not getattr(self, "_zero_stock_on", False):
                try:
                    zx, zy = self.anc.get("ob_dlg_zero_stock", (496, 354))
                    # 先截屏识别「显示0库存」复选框文字，再决定点击位置；识别不到才回退锚点
                    self._vision_click(["显示0库存", "显示0", "0库存"], anchor=(zx, zy),
                                       hwnd=dlg_hwnd, label="显示0库存复选框",
                                       retries=0, settle=False)
                    time.sleep(0.4)
                    self._zero_stock_on = True
                except Exception:
                    pass
        if hit:
            # 多条同批号时优先等级一致的
            same = [r for r in hit if re.sub(r"\s+", "", str(
                r.get("等级", {}).get("value") or "")).upper()
                == re.sub(r"\s+", "", str(item.get("grade") or "")).upper()]
            row = (same or hit)[0]
            rect = row.get("数量", {}).get("rect")
            row_rect = tuple(rect) if rect is not None else None
        if row_rect is None:
            row_rect = self._locate_stock_row(dlg, item)   # 兜底：老办法逐行扫
        if row_rect is None:
            try:
                dlg.GetWindowPattern().Close()
            except Exception:
                pyautogui.press("esc")
            time.sleep(0.4)
            msg = (f"批号 {item['batch_no']}（等级 {item.get('grade')}）在 POC 玻璃厂库存里没找到，"
                   f"或可用数量为 0，无法录入该行")
            self.warnings.append(msg)
            raise RuntimeError(f"第{line_no}条：{msg}")
        qx = (row_rect[0] + row_rect[2]) // 2
        qy = (row_rect[1] + row_rect[3]) // 2
        pyautogui.click(check_x, qy); time.sleep(0.5)

        # 4) 双击目标行数量格，带回单据（弹窗关闭）
        pyautogui.doubleClick(qx, qy); time.sleep(0.7)

        # 5) 新行进入明细表格：用 UIA 定位滚动条把表格滚到底，点最后一行读底部『记录 X of N』，
        #    确认记录数恰好 +1（新行已追加且进入可编辑状态），全程不按固定屏幕坐标/固定行号。
        self._force_front(self.doc_hwnd, maximize=False)
        time.sleep(0.3)
        grid = self._make_grid(print)
        expected = int(getattr(self, "_outbound_total", 0) or 0) + 1
        cur = total = None
        raw = ""
        for _try in range(6):
            cur, total, raw = grid.goto_bottom_focus_last(expect_total=expected)
            if total is not None and total == expected:
                break
            time.sleep(0.45)
        if total is None:
            raise RuntimeError(f"第{line_no}条 新增后无法读取底部『记录 X of N』（OCR：{raw}），已停止")
        if total != expected:
            raise RuntimeError(
                f"第{line_no}条 新增后记录数未加 1：底部显示 记录{cur}of{total}，应为 {expected}；"
                f"批号 {item['batch_no']} 可能未成功带入，已停止")
        self._outbound_total = total
        cur, total, raw = grid.read_status(retries=2)
        if cur is None:
            cur = expected
        if cur != expected:
            # 滚到底后点末行确认当前记录即新增的末行
            grid.click_row_cell(max(0, len(grid.visible_rows()) - 1))
            cur, total2, raw = grid.read_status(retries=3)
            if total2 is not None:
                self._outbound_total = total2
                total = total2
        idx, bottom_vals = self._locate_bottom_target(grid, item)
        if idx is None:
            _bp = self._row_identity_problems(bottom_vals, item) if bottom_vals else ["底行未读到任何单元格"]
            _bb = self._row_col(bottom_vals, "批号", "批次") or "空"
            _br = self._row_col(bottom_vals, "等级") or "空"
            raise RuntimeError(
                f"第{line_no}条 新增行身份不符：表格底行批号={_bb}，清单={item['batch_no']}；"
                f"底行等级={_br}，清单={item.get('grade') or '空'}；差异：{'；'.join(_bp) or '未读到底行'}；已停止")
        _sn0 = self._row_spec_note(bottom_vals, item)
        if _sn0:
            print(f"  ℹ 第{line_no}条 {_sn0}")
        print(f"  [明细] 记录计数 {cur}/{total}，末行批号={item['batch_no']} 确认，开始填件数/重量…")

        # 6) 填最后一行：写件数 → 回读重量（不符写清单重量）→ 批号/规格/等级/件数/重量逐格回读，
        #    不符当场重填并记录『第 X 行回读不符，已重填』。
        self.fill_current_last_row(item, line_no, print, kind="outbound")
        # 货位必须逐行确认：POC 偶尔不会给新增行自动带出货位，空货位会导致审核被拦（单据留在待审核）
        self._ensure_outbound_row_slot(item, line_no, print, kind="outbound")
        self._shot(f"line_{line_no}_{item['batch_no']}")
        print(f"  第{line_no}条 批号={item['batch_no']} 件数={item['pieces']} 重量={item['weight']} 已逐格回读校验")

    # 工具栏按钮在「操作菜单」内的固定顺序（自绘 DevExpress，按遍历顺序枚举）
    TOOLBAR_ORDER = ["保存", "删除", "审核", "弃审", "预览", "打印"]

    def _toolbar_buttons(self, doc):
        """收集单据窗顶部「操作菜单」工具栏内、矩形有效的按钮 [(name, rect)]。
        注意：明细列头还有一个排序工具栏（增加组/排序/向上/向下），必须按名称或
        顶部位置（Y<120）区分开，避免枚举到列头按钮。"""
        btns = []
        tbs = []

        def collect_tb(x, d=0):
            try:
                if x.ControlTypeName == "ToolBarControl":
                    tbs.append(x)
                for ch in x.GetChildren():
                    collect_tb(ch, d + 1)
            except Exception:
                pass

        collect_tb(doc)
        tb = None
        for x in tbs:
            if "操作菜单" in (x.Name or ""):
                tb = x
                break
        if tb is None:
            for x in tbs:
                r = x.BoundingRectangle
                if r.top < 120 and r.right > r.left:
                    tb = x
                    break
        scope = tb if tb is not None else doc

        def collect(x, d=0):
            try:
                if x.ControlTypeName == "ButtonControl":
                    r = x.BoundingRectangle
                    if r.right > r.left and r.bottom > r.top:
                        btns.append((x.Name or "", r))
                for ch in x.GetChildren():
                    collect(ch, d + 1)
            except Exception:
                pass

        collect(scope)
        return btns

    def _click_toolbar_button(self, name: str, anc_key: str):
        """点单据窗顶部工具栏按钮：先置前单据窗，限定工具栏内按 Name/顺序取真实矩形，
        避免全局深度搜索误命中明细区同名按钮；最后才用坐标锚点兜底。"""
        doc = self._doc_win()
        self._force_front(doc.NativeWindowHandle, maximize=False)
        time.sleep(0.2)
        import pyautogui
        btns = self._toolbar_buttons(doc)
        target = None
        for nm, r in btns:
            if nm.strip() == name:
                target = r
                break
        if target is None and name in self.TOOLBAR_ORDER:
            i = self.TOOLBAR_ORDER.index(name)
            if i < len(btns):
                target = btns[i][1]
        if target is not None:
            pyautogui.click((target.left + target.right) // 2,
                            (target.top + target.bottom) // 2)
            time.sleep(0.3)
            return
        sx, sy = self.doc_anc.get(anc_key)
        if not sx:
            sx, sy = (self.anc.get("out_doc", {}) or {}).get(anc_key) \
                or (self.anc.get("in_doc", {}) or {}).get(anc_key)
        # UIA 没枚举到按钮矩形时：先截屏识别工具栏里的按钮文字再点击，位置变了也能找到；最后才坐标兜底
        if sx:
            if self._vision_click([name], anchor=(sx, sy), hwnd=doc.NativeWindowHandle,
                                  label=f"工具栏_{name}", retries=1, prefer="top", settle=False):
                time.sleep(0.3)
                return
            print(f"  [警告] 工具栏按钮「{name}」OCR 也未识别到，回退原坐标")
            pyautogui.click(sx, sy)
        else:
            print(f"  [警告] 工具栏按钮「{name}」无坐标兜底，请人工点选")
            return

    def review_outbound_doc(self, items: list, log=print, is_adjust: bool = False, win=None) -> dict:
        """保存前整单复核：滚回顶部逐屏回读全部 N 行（用滚动条+底部记录计数定位），
        核对行数、逐行批号/规格/等级/件数/重量、明细合计与底部合计栏；任一不符禁止保存/审核。"""
        grid = self._make_grid(log, win=win)
        self._force_front(win.NativeWindowHandle if win is not None else self.doc_hwnd, maximize=False)
        label = "其他出库单" if is_adjust else "领用出库单"
        log(f"[整单复核] {label}：滚回顶部→按底部『记录 X of N』逐屏回读全部明细→核对行数与合计…")
        rows_by_no, total, problems = grid.collect_all_rows(log)
        problems = list(problems)
        exp_pcs = round(sum((self._to_float(it.get("pieces")) or 0.0) for it in items), 2)
        exp_wt = round(sum((self._to_float(it.get("weight")) or 0.0) for it in items), 2)
        doc_pcs = doc_wt = 0.0
        mismatches = []
        for i, it in enumerate(items, 1):
            row = rows_by_no.get(i)
            if row is None:
                msg = f"第 {i} 行缺失（清单批号 {it.get('batch_no')} {it.get('pieces')} 件 / {it.get('weight')} kg）"
                problems.append(msg)
                log(f"  [整单复核] 第 {i}/{len(items)} 行 {it.get('batch_no')} ✘ {msg}")
                continue
            p = self._to_float(self._row_col(row, "件数")) or 0.0
            w = self._to_float(self._row_col(row, "重量")) or 0.0
            doc_pcs += p; doc_wt += w
            pr = self._row_all_problems(row, it)
            pr += self._row_slot_problems(row, it)
            if pr:
                mismatches.append({"row": i, "batch": self._row_col(row, "批号"), "problems": pr})
                problems.append(f"第 {i} 行不符：{'；'.join(pr)}")
                log(f"  [整单复核] 第 {i}/{len(items)} 行 {self._row_col(row, '批号')} ✘ {'；'.join(pr)}")
            else:
                _sn = self._row_spec_note(row, it)
                log(f"  [整单复核] 第 {i}/{len(items)} 行 批号={self._row_col(row, '批号')} "
                    f"规格={self._row_col(row, '规格')} 等级={self._row_col(row, '等级')} "
                    f"货位={self._row_col(row, '货位') or '(空)'} "
                    f"件数={self._row_col(row, '件数')} 重量={self._row_col(row, '重量')} 一致 ✔"
                    + (f"（{_sn}）" if _sn else ""))
        if total is not None and total != len(items):
            problems.append(f"行数不符：单据记录数 {total} 行，清单 {len(items)} 行")
        for no in sorted(rows_by_no):
            if no > len(items):
                row = rows_by_no[no]
                problems.append(f"单据多出第 {no} 行：批号={self._row_col(row, '批号')} "
                                f"件数={self._row_col(row, '件数')} 重量={self._row_col(row, '重量')}")
        doc_pcs = round(doc_pcs, 2); doc_wt = round(doc_wt, 2)
        log(f"[整单复核] 行数：单据 {len(rows_by_no)} 行（记录计数 {total}），清单 {len(items)} 行；"
            f"明细合计：单据 {doc_pcs} 件 / {doc_wt} kg，清单 {exp_pcs} 件 / {exp_wt} kg")
        if abs(doc_pcs - exp_pcs) > 0.011:
            problems.append(f"件数合计不符：单据逐行合计 {doc_pcs}，清单 {exp_pcs}")
        if abs(doc_wt - exp_wt) > 0.011:
            problems.append(f"重量合计不符：单据逐行合计 {doc_wt}，清单 {exp_wt}")
        if is_adjust:
            # 其他入库/其他出库单据界面没有底部合计栏（底栏只有『记录 X of N』+滚动条），
            # 不再用底部 OCR 读合计（会误读明细行/状态栏数字）；
            # 行数、逐行回读、单据明细合计 vs 清单合计仍全部强制校验。
            footer, raw = (None, None), []
            log("[整单复核] 其他出入库单无底部合计框：按逐行回读合计+清单合计校验（逐行/合计/行数均保留）")
        else:
            footer, raw = grid.read_totals(retries=3)
            fp, fw = footer
            if fp is None or fw is None:
                problems.append(f"未能读取底部合计栏（OCR 结果：{raw}）")
            else:
                log(f"[整单复核] 底部合计栏 OCR：{fp} 件 / {fw} kg")
                if abs(fp - exp_pcs) > 0.011:
                    problems.append(f"底部件数合计不符：单据底部 {fp}，清单 {exp_pcs}")
                if abs(fw - exp_wt) > 0.011:
                    problems.append(f"底部重量合计不符：单据底部 {fw}，清单 {exp_wt}")
                if abs(fp - doc_pcs) > 0.011 or abs(fw - doc_wt) > 0.011:
                    problems.append(f"底部合计 {fp} 件 / {fw} kg 与逐行回读合计 {doc_pcs} 件 / {doc_wt} kg 不一致")
        fp, fw = footer
        ok = not problems
        self._outbound_require_review = True
        self._outbound_review_ok = ok
        shot_path = ""
        if not ok:
            try:
                import log_manager
                hwnd = win.NativeWindowHandle if win is not None else getattr(self, "doc_hwnd", None)
                shot_path = log_manager.capture_failure_shot(
                    batch=str((items[0] if items else {}).get("batch_no", "")),
                    reason="整单复核未通过",
                    poc_hwnd=hwnd, run_id=self.run_id or None)
                if shot_path:
                    log(f"[整单复核] 失败截图：{shot_path}")
            except Exception as e:
                log(f"[整单复核] 失败截图异常：{type(e).__name__}: {e}")
        log(f"[整单复核] 结果：{'通过 ✔' if ok else '未通过 ✘，已禁止保存和审核'}；共 {len(problems)} 项问题")
        for p in problems:
            log(f"  [禁止保存] {p}")
        return {"ok": ok, "problems": problems, "row_mismatches": mismatches,
                "rows": rows_by_no, "total": total, "doc_sum": (doc_pcs, doc_wt),
                "footer": (fp, fw), "footer_checked": not is_adjust,
                "expected_sum": (exp_pcs, exp_wt), "shot": shot_path}

    @_tuned_step("save_click")
    def save(self):
        self._t_sleep("save_click")
        if not self.cfg["save_document"]:
            print("[跳过] 未开启 --save，单据保持未保存草稿。")
            return
        # 保存前闸门：表头必填项校验 + 整单复核通过（若本流程做过复核）
        missing, values = self.validate_outbound_header()
        if missing:
            detail = "、".join(f"{k}={values.get(k) or '空'}" if isinstance(k, str) and k in values else str(k)
                               for k in missing)
            raise RuntimeError(f"出库单表头必填项不完整：{detail}；已禁止保存/审核")
        if getattr(self, "_outbound_require_review", False) and not getattr(self, "_outbound_review_ok", False):
            raise RuntimeError("保存前整单复核未通过（行数或合计/逐行比对不符），已禁止保存/审核")
        self._click_toolbar_button("保存", "toolbar_save")
        time.sleep(1.0)
        self._shot("saved")
        print("[已保存] 单据为待审核状态，未审核。")

    def _read_doc_approval_state(self, win=None) -> str:
        """OCR 回读单据顶部审核状态：approved / pending / unknown:原文 / ''。
        只截单据窗上部状态区，避免把工具栏『审核/弃审』按钮文字混进来。"""
        try:
            import win32gui
            from PIL import ImageGrab
            import poc_docgrid as dg
            hwnd = win.NativeWindowHandle if win is not None else self.doc_hwnd
            if not hwnd:
                return ""
            l, t, r, b = win32gui.GetWindowRect(int(hwnd))
            w, h = r - l, b - t
            if w < 200 or h < 100:
                return ""
            box = (l + int(w * 0.20), t + int(h * 0.04), l + int(w * 0.95), t + int(h * 0.34))
            im = ImageGrab.grab(bbox=box)
            texts = [str(x[0]) for x in dg.ocr_image(im)]
            joined = re.sub(r"\s+", "", "".join(texts))
            if "待审核" in joined or "未审核" in joined or "待审" in joined:
                return "pending"
            if "审核通过" in joined or "已审核" in joined or "已审" in joined:
                return "approved"
            return "unknown:" + joined[:60]
        except Exception as e:
            return f"error:{type(e).__name__}:{e}"

    def _approve_and_verify(self, label: str, win=None, anc_key: str = "toolbar_approve",
                            shot_tag: str = "approved") -> bool:
        """点工具栏【审核】并回读顶部状态，确认真的从待审核变为审核通过；
        未生效（例如明细货位为空被 POC 拦截/按钮没点到）则抛错，绝不假报『已审核』。"""
        import pyautogui
        self._click_toolbar_button("审核", anc_key)
        time.sleep(0.9)
        st = self._read_doc_approval_state(win)
        if st == "approved":
            self._shot(shot_tag)
            print(f"[审核] {label} 已审核（状态回读=审核通过）")
            return True
        # 有些情况下首次点击落在校验弹窗上/尚未刷新：再等一次；仍非审核通过再尝试一次点击
        time.sleep(0.4)
        st = self._read_doc_approval_state(win)
        if st == "approved":
            self._shot(shot_tag)
            print(f"[审核] {label} 已审核（状态回读=审核通过）")
            return True
        # 若按钮点击被弹窗阻住，先尝试按回车/关掉提示后重点一次（仅一次）
        try:
            pyautogui.press("enter")
            time.sleep(0.35)
        except Exception:
            pass
        st = self._read_doc_approval_state(win)
        if st == "approved":
            self._shot(shot_tag)
            print(f"[审核] {label} 已审核（状态回读=审核通过）")
            return True
        self._click_toolbar_button("审核", anc_key)
        time.sleep(0.9)
        st = self._read_doc_approval_state(win)
        if st == "approved":
            self._shot(shot_tag)
            print(f"[审核] {label} 已审核（状态回读=审核通过）")
            return True
        self._shot(shot_tag + "_not_approved")
        raise RuntimeError(f"{label}审核未生效：单据状态回读为 {st or '未知'}（仍不是审核通过；"
                           f"请检查明细货位是否为空或被 POC 提示拦截）")

    @_tuned_step("approve_click")
    def approve(self):
        self._t_sleep("approve_click")
        if not self.cfg["approve_document"]:
            return
        missing, _ = self.validate_outbound_header()
        if missing:
            raise RuntimeError(f"出库单表头必填项不完整：{'、'.join(str(x) for x in missing)}；已禁止审核")
        if getattr(self, "_outbound_require_review", False) and not getattr(self, "_outbound_review_ok", False):
            raise RuntimeError("保存前整单复核未通过，已禁止审核")
        self._approve_and_verify("出库单", win=None, anc_key="toolbar_approve", shot_tag="approved")

    # ==================== 其他出入库补平 ====================
    @staticmethod
    def _norm(s) -> str:
        return re.sub(r"\s+", "", str(s or "")).upper()

    def _grade_eq(self, g1, g2) -> bool:
        a, b = self._norm(g1), self._norm(g2)
        if a == b:
            return True
        # “试AA / AA”“过A / A”这类前后缀容错
        return a.lstrip("试") == b.lstrip("试") or a.rstrip("过") == b.rstrip("过")

    def _pid_visible_windows(self) -> list:
        """枚举 POC 进程当前可见窗口 [(hwnd, title, rect)]（含顶层弹出参照窗，UIA 树里常挂在主窗之外）。"""
        import win32gui, win32process
        try:
            pid = self.main.ProcessId
        except Exception:
            return []
        out = []
        def cb(h, _):
            try:
                if not win32gui.IsWindowVisible(h) or win32gui.IsIconic(h):
                    return
                r = win32gui.GetWindowRect(h)
                if r[2] - r[0] < 50 or r[3] - r[1] < 50:
                    return
                _, wp = win32process.GetWindowThreadProcessId(h)
                if wp != pid:
                    return
                out.append((h, (win32gui.GetWindowText(h) or "").strip(), r))
            except Exception:
                pass
        try:
            win32gui.EnumWindows(cb, None)
        except Exception:
            pass
        return out

    def _topmost_popup(self):
        """取当前浮起的参照/存货弹窗。按句柄排除主窗、单据窗与列表页签（这些是顶层独立窗，
        不一定在 main 的 UIA 子树里，所以用 Win32 枚举 POC 进程可见窗口再转 UIA）。"""
        try:
            main_h = self.main.NativeWindowHandle
        except Exception:
            return None
        doc = getattr(self, "adjust_doc", None)
        doc_owns = set()
        for w in (doc, getattr(self, "_doc_win_cache", None)):
            try:
                if w is not None and w.NativeWindowHandle:
                    doc_owns.add(w.NativeWindowHandle)
            except Exception:
                pass
        try:
            doc_h = getattr(self, "doc_hwnd", 0) or 0
            if doc_h:
                doc_owns.add(doc_h)
        except Exception:
            pass
        icons = ((self.full_cfg or {}).get("anchors", {}).get("nav", {}).get("icons", {}) or {})
        keep_titles = set(icons.keys()) | {
            "POC", self.cfg.get("poc_window_title", "POC"),
            "领用出库", "原料出库-其他", "原料入库-其他",
            "我的领用", "原料库存明细",
        }
        cands = []
        for h, title, r in self._pid_visible_windows():
            if h == main_h or h in doc_owns:
                continue
            if title in keep_titles or title.endswith("列表"):
                continue
            # 单据窗其它标题变体（如带后缀）也不当弹窗
            if any(title.startswith(t) for t in ("领用出库", "原料出库-", "原料入库-")):
                continue
            try:
                ctrl = self.ua.ControlFromHandle(h)
                if ctrl is None:
                    continue
                cands.append((h, title, r, ctrl))
            except Exception:
                pass
        if not cands:
            return None
        # 前台弹窗优先；其次标题『查询』（存货/参照弹窗）；再按面积最小
        try:
            import win32gui
            fg = win32gui.GetForegroundWindow()
        except Exception:
            fg = 0
        for h, title, r, ctrl in cands:
            if h == fg:
                return ctrl
        for h, title, r, ctrl in cands:
            if title == "查询":
                return ctrl
        cands.sort(key=lambda t: (t[2][2] - t[2][0]) * (t[2][3] - t[2][1]))
        return cands[0][3]

    def _popup_rows(self, popup) -> list:
        """读参照/存货弹窗可视行，返回 [{列: {"value":..., "rect":(l,t,r,b)}}] 按行序。"""
        cells = {}

        def collect(ctrl, depth=0):
            if depth > 12:
                return
            try:
                if ctrl.ControlTypeName == "DataItemControl":
                    nm = ctrl.Name or ""
                    if " row " in nm:
                        col, idx = nm.rsplit(" row ", 1)
                        try:
                            idx = int(idx)
                        except Exception:
                            return
                        val = None
                        try:
                            val = ctrl.GetValuePattern().Value
                        except Exception:
                            val = None
                        rr = ctrl.BoundingRectangle
                        cells.setdefault(idx, {})[col] = {
                            "value": val,
                            "rect": (rr.left, rr.top, rr.right, rr.bottom),
                            "control": ctrl,
                        }
                for ch in ctrl.GetChildren():
                    collect(ch, depth + 1)
            except Exception:
                pass
        collect(popup)
        return [cells[i] for i in sorted(cells)]

    def _popup_search_edit(self, popup):
        """定位存货弹窗底部网格的快速搜索框（最宽、y 偏下的 EditControl）。"""
        eds = []

        def walk(x, d=0):
            if d > 10:
                return
            try:
                if x.ControlTypeName == "EditControl":
                    eds.append(x)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(popup)
        if not eds:
            return None
        eds.sort(key=lambda e: -(e.BoundingRectangle.right - e.BoundingRectangle.left))
        low = [e for e in eds if e.BoundingRectangle.top >= 300]
        return low[0] if low else eds[0]

    def _popup_btn(self, popup, name: str, fallback=None):
        """在弹窗内按名称找按钮矩形中心；UIA 找不到时先截屏识别弹窗内的按钮文字（位置变了也能找到），
        最后才回退配置坐标（屏幕坐标）。"""
        found = []

        def walk(x, d=0):
            if d > 10:
                return
            try:
                if x.ControlTypeName == "ButtonControl":
                    r = x.BoundingRectangle
                    if (x.Name or "").strip() == name and r.right > r.left:
                        found.append(r)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(popup)
        if found:
            r = found[0]
            return ((r.left + r.right) // 2, (r.top + r.bottom) // 2)
        # UIA 没枚举到：截屏识别弹窗范围内的按钮文字
        try:
            hwnd = popup.NativeWindowHandle if popup is not None else None
            xy = self._vision_find_xy([name], anchor=tuple(fallback) if fallback else None,
                                      hwnd=hwnd, label=f"弹窗按钮_{name}")
            if xy and (not fallback or tuple(xy) != tuple(fallback)):
                return tuple(xy)
        except Exception:
            pass
        return tuple(fallback) if fallback else None

    def _popup_filter_text(self, popup, text, search_btn):
        """在存货弹窗搜索框写入批号并点搜索。先 UIA 聚焦 Edit 再粘贴，回读校验，失败重试。"""
        import pyautogui
        edit = self._popup_search_edit(popup)
        got = ""
        for _ in range(2):
            try:
                edit.SetFocus(); time.sleep(0.15)
                pyautogui.hotkey("ctrl", "a"); time.sleep(0.08)
                self._set_clipboard(text); pyautogui.hotkey("ctrl", "v"); time.sleep(0.15)
                try:
                    got = str(edit.GetValuePattern().Value or "").strip()
                except Exception:
                    got = str(text)
                if got:
                    break
            except Exception:
                time.sleep(0.15)
        btn = self._popup_btn(popup, "搜索", search_btn)
        if btn:
            pyautogui.click(*btn)
        time.sleep(1.0)
        return got

    def _dblclick_row(self, popup, idx: int, col: str = "编号"):
        import pyautogui
        rows = self._popup_rows(popup)
        if idx >= len(rows):
            return
        cell = rows[idx].get(col) or next(iter(rows[idx].values()))
        l, t, r, b = cell["rect"]
        pyautogui.doubleClick((l + r) // 2, (t + b) // 2)
        time.sleep(0.25)

    def _check_row(self, popup, idx: int):
        import pyautogui
        rows = self._popup_rows(popup)
        if idx >= len(rows):
            return
        cell = rows[idx].get("选择") or rows[idx].get("复选")
        if not cell:
            return
        val = str(cell.get("value") or "")
        checked = ("校验" in val) and (not val.startswith("非"))
        if checked:
            return  # 已勾选，不重复点击（再点会取消）
        l, t, r, b = cell["rect"]
        pyautogui.click((l + r) // 2, (t + b) // 2)
        time.sleep(0.2)

    def _doc_window_alive(self, win) -> bool:
        """判断 UIA 窗口控件句柄是否仍然有效。"""
        try:
            h = win.NativeWindowHandle
            return bool(h) and bool(ctypes.windll.user32.IsWindow(h))
        except Exception:
            return False

    def _wait_adjust_doc(self, win_title: str, timeout: float = 8.0):
        """等补平单据窗弹出：超时轮询 + 标题包含式模糊匹配（POC 单据窗标题常带后缀），
        且要求窗口句柄有效。找到返回窗口控件，超时返回 None。"""
        box = {}

        def probe():
            w = self._find_child(win_title)
            if w is not None and self._doc_window_alive(w):
                box["win"] = w
                return True
            h = find_window_by_title(win_title) or find_window_by_title(win_title, contains=True)
            if h and ctypes.windll.user32.IsWindow(h):
                box["hwnd"] = h
                return True
            return False

        if self._wait(probe, timeout, interval=0.25):
            if "win" in box:
                return box["win"]
            if "hwnd" in box:
                try:
                    return self.ua.ControlFromHandle(box["hwnd"])
                except Exception:
                    return None
        return None

    @_tuned_step("open_doc")
    def open_adjust_doc(self, kind: str, attempts: int = 3, wait_sec: float = 8.0,
                        on_fail_shot=None):
        """打开一张其他入库(补入)/其他出库(调减)单，选好操作人与类型。kind: inbound/outbound。

        等待单据窗弹出：超时轮询 + 包含式模糊标题匹配（POC 标题常带后缀），失败自动重试
        attempts 次；每次失败回调 on_fail_shot(原因) 留证。全部失败抛 AdjustDocOpenError，
        由上层把当前条目标失败、跳过继续下一条。
        """
        import pyautogui
        is_in = kind == "inbound"
        anch_key = "other_in_doc" if is_in else "other_out_doc"
        anch = self.full_cfg["anchors"][anch_key]
        list_name = "原料其它入库列表" if is_in else "原料其它出库列表"
        win_title = anch["window_title"]
        last_err = ""
        attempts = max(1, int(attempts))
        for attempt in range(1, attempts + 1):
            self.adjust_doc = None
            self.doc_hwnd = None
            try:
                self._close_doc_windows()
                self.ensure_list_page(list_name, timeout=self.LIST_PAGE_READY_TIMEOUT,
                                      retries=self.LIST_PAGE_READY_RETRIES, allow_reuse=True,
                                      log=self._ensure_log(), raise_on_fail=True)
                child = self._find_mdi_child(list_name) or self.main
                if child is None:
                    for _ in range(16):
                        time.sleep(0.25)
                        child = self._find_mdi_child(list_name) or self.main
                        if child is not None:
                            break
                if child is None:
                    raise RuntimeError(f"POC 主窗口未就绪：{list_name}")
                # 从别的列表切过来时本页签可能在后台，不前置点新增会落到前台另一张表、单据窗弹不出来
                self._force_front(child.NativeWindowHandle, maximize=False)
                time.sleep(0.4)
                child.SetActive()
                time.sleep(self._step())

                add = self.full_cfg["anchors"]["list_add_btn"][list_name]
                # 先截屏识别列表页【新增】按钮（限定列表窗范围，优先靠上），位置变了也能重新找到
                self._vision_click(["新增"], anchor=add, hwnd=child.NativeWindowHandle,
                                   label=f"列表新增_{list_name}", retries=1, prefer="top", settle=False)
                doc = self._wait_adjust_doc(win_title, timeout=wait_sec)
                if doc is None:
                    raise RuntimeError(f"未弹出单据窗『{win_title}』"
                                       f"（等待 {wait_sec:.0f}s 超时，第 {attempt}/{attempts} 次）")

                doc.SetActive()
                time.sleep(self._step())
                self.adjust_doc = doc
                self.doc_hwnd = doc.NativeWindowHandle
                self.adjust_anch = anch
                self.adjust_kind = kind
                self._adjust_line = 0
                # 新单据尚未复核：保存/审核前必须通过 review_adjust_doc/review_outbound_doc
                self._outbound_require_review = True
                self._outbound_review_ok = False

                self._fill_adjust_header(kind)
                self._ensure_adjust_date()
                try:
                    _c, _t, _raw = self._make_grid(print).record_count()
                    self._adjust_total = int(_t or 0)
                except Exception:
                    self._adjust_total = 0
                self._adjust_items_expected = 0
                self._shot(f"adjust_{kind}_open")
                print(f"  单据窗已打开：{doc.Name}（第 {attempt} 次成功）")
                return anch
            except Exception as e:
                last_err = f"{type(e).__name__}: {e}"
                print(f"  [补平开单] 第 {attempt}/{attempts} 次失败：{last_err}")
                try:
                    if callable(on_fail_shot):
                        on_fail_shot(f"开单失败_第{attempt}次：{last_err}")
                except Exception:
                    pass
                try:
                    self._close_doc_windows()
                except Exception:
                    pass
                time.sleep(0.8)
        raise AdjustDocOpenError(f"未弹出单据窗『{win_title}』（已重试 {attempts} 次）：{last_err}")

    # ---- 补平单的日期/数量强校验 ----
    def _ensure_adjust_date(self):
        """开单后立刻把『日期』写成业务日期并回读断言；不一致抛错，禁止继续录。"""
        date = str(getattr(self, "doc_date", "") or "")
        if not date or not getattr(self, "doc_hwnd", None):
            return
        import poc_preflight as pf
        pf.ensure_doc_date(self, self.doc_hwnd, date, print)

    def _assert_adjust_date(self, tag=""):
        date = str(getattr(self, "doc_date", "") or "")
        if not date or not getattr(self, "doc_hwnd", None):
            return
        import poc_preflight as pf
        pf.assert_doc_date(self, self.doc_hwnd, date, print, tag=tag)

    @staticmethod
    def _assert_adjust_amount(item: dict):
        """件数/重量强校验。
        - 普通补平：件数>0、重量>0 才允许建单（POC 不接受 0 件单；重量尾差不该走建单）。
        - 账外批次按重量调减（weight_only，POC 库存件数=0 但有重量，如 E-726080072C）：
          实测 POC 其他出库单允许该存货行『件数 0.00 / 重量 5040.00』直接带入并保存，
          所以件数为 0 不拦，但重量必须 >0。"""
        pcs = PocClient._to_float(item.get("pieces"))
        wt = PocClient._to_float(item.get("weight"))
        if item.get("weight_only"):
            if pcs is None or pcs < -0.01:
                raise RuntimeError(
                    f"按重量调减的账外批次件数异常（{item.get('batch_no')} 件数={item.get('pieces')}）")
        elif pcs is None or pcs <= 0:
            raise RuntimeError(
                f"补平件数必须大于 0（{item.get('batch_no')} 件数={item.get('pieces')}），"
                f"禁止建单：件差为 0 的只能进重量尾差清单")
        if wt is None or wt <= 0:
            raise RuntimeError(
                f"补平重量必须大于 0（{item.get('batch_no')} 重量={item.get('weight')}），禁止建单")

    def _pick_adjust_operator(self, anch: dict):
        """其他出库/入库单操作人：优先 UIA AutomationId=tUser 走统一参照选择，
        无该控件时回退到锚点打开弹窗 + 按配置值精确搜索选择。"""
        fixed = (self.full_cfg or {}).get("fixed_outbound", {})
        target = str(fixed.get("operator") or "玻璃厂生产公用").strip()
        doc = getattr(self, "adjust_doc", None)
        if doc is not None and self._doc_ctrl(doc, "tUser") is not None:
            if self._pick_ref_field_uia(doc, "tUser", target, "操作人"):
                print(f"  操作人已选：{target}")
                return
        import pyautogui
        # 操作人参照：先截屏识别「打开/选择/…」参照按钮再点击（限定在单据窗内、近锚点优先，避免点到字段标签），
        # 识别不到回退原锚点；弹窗与选择逻辑仍是固定逻辑
        self._vision_click(["打开", "选择", "参照", "…", "..."], anchor=anch["operator_open"],
                           hwnd=getattr(doc, "NativeWindowHandle", None),
                           label="补平操作人参照", retries=0, settle=False)
        if not self._wait_popup(2.0):
            raise RuntimeError("操作人参照弹窗未弹出")
        popup = self._topmost_popup()
        cell = self._pick_from_ref_popup(popup, target)
        if cell is None:
            rows = self._popup_rows(popup) if popup else []
            raise RuntimeError(f"操作人参照未找到 {target}：{[list(r) for r in rows][:5]}")
        l, t, r, b = cell.get("rect")
        pyautogui.doubleClick((l + r) // 2, (t + b) // 2)
        time.sleep(0.8)
        self._wait_popup_close(1.5)
        if doc is not None:
            cur = self._ctrl_value(self._doc_ctrl(doc, "tUser"))
            if self._norm_txt(cur) != self._norm_txt(target) and self._norm_txt(target) not in self._norm_txt(cur):
                raise RuntimeError(f"操作人已点选但回读为『{cur}』，应为『{target}』")
        print(f"  操作人已选：{target}")

    def _peek_anchor_text(self, anch: dict, key: str) -> str:
        """旧模板无 AutomationId 时，用 UIA ControlFromPoint 读锚点位置控件文本（只读）。"""
        try:
            x, y = anch[key]
            ctrl = self.ua.ControlFromPoint(x, y)
        except Exception:
            return ""
        for _ in range(6):
            if ctrl is None:
                break
            try:
                for pat in ("GetValuePattern", "GetLegacyIAccessiblePattern"):
                    try:
                        v = getattr(ctrl, pat)().Value
                        if v is not None and str(v).strip():
                            return str(v).strip()
                    except Exception:
                        pass
                nm = (ctrl.Name or "").strip()
                if nm and "WindowsForms" not in nm and not nm.startswith("GUID"):
                    return nm
                ctrl = ctrl.GetParentControl()
            except Exception:
                break
        return ""

    def validate_adjust_header(self, kind: str):
        """其他出库/入库单保存前表头必填校验；返回 (missing:[中文名], values:{字段:值})。"""
        doc = getattr(self, "adjust_doc", None)
        if doc is None:
            return ["单据窗未打开"], {}
        missing, values = [], {}
        anch = getattr(self, "adjust_anch", None) or {}

        def getv(*aids):
            for aid in aids:
                c = self._doc_ctrl(doc, aid)
                if c is not None:
                    v = self._ctrl_value(c).strip()
                    if v:
                        return v
            return ""

        wh = getv("tWare", "tWarehouse") or self._peek_anchor_text(anch, "warehouse_edit")
        values["仓库"] = wh
        if not wh:
            missing.append("仓库")
        op = getv("tUser", "tOperator") or self._peek_anchor_text(anch, "operator_edit")
        values["操作人"] = op
        if not op:
            missing.append("操作人")
        typ_anch = "in_type_edit" if kind == "inbound" else "out_type_edit"
        if kind == "inbound":
            typ = getv("tBusType", "tInType", "tOutType", "tType") or self._peek_anchor_text(anch, typ_anch)
            values["入库类型"] = typ
            if not typ:
                missing.append("入库类型")
            elif "其他入库" not in typ and "1003" not in typ:
                missing.append(f"入库类型(当前{typ}，应为其他入库)")
        else:
            typ = getv("tBusType", "tOutType", "tInType", "tType") or self._peek_anchor_text(anch, typ_anch)
            values["出库类型"] = typ
            if not typ:
                missing.append("出库类型")
            elif "其他出库" not in typ and "2003" not in typ:
                missing.append(f"出库类型(当前{typ}，应为其他出库)")
        # 若该单据模板也有领用部门/领用人控件，则一并要求非空
        dep_c = self._doc_ctrl(doc, "tDep")
        if dep_c is not None:
            dep = self._ctrl_value(dep_c).strip()
            values["领用部门"] = dep
            if not dep:
                missing.append("领用部门")
        recv_c = self._doc_ctrl(doc, "tDepStaff")
        if recv_c is not None:
            recv = self._ctrl_value(recv_c).strip()
            values["领用人"] = recv
            if not recv:
                missing.append("领用人")
        dval = getv("tDate")
        values["日期"] = dval
        if not dval:
            missing.append("日期")
        else:
            m = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", dval)
            dnorm = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else dval
            doc_date = str(getattr(self, "doc_date", "") or "").strip()
            if doc_date and dnorm != doc_date:
                missing.append(f"日期(当前{dnorm}，应为{doc_date})")
        return missing, values

    def _fill_adjust_header(self, kind: str):
        """其他出库/入库单表头：仓库、操作人、出库类型按配置/UIA 自动选并回读校验；
        若模板含领用部门/领用人也按固定配置选上。"""
        import pyautogui
        anch = self.adjust_anch
        doc = self.adjust_doc
        fixed = (self.full_cfg or {}).get("fixed_outbound", {})
        # 仓库
        wh_target = str(fixed.get("warehouse") or "华茂原料仓库-玻璃厂").strip()
        wh_c = self._doc_ctrl(doc, "tWare")
        if wh_c is not None:
            cur = self._ctrl_value(wh_c)
            if self._norm_txt(cur) != self._norm_txt(wh_target):
                if not self._pick_ref_field_uia(doc, "tWare", wh_target, "仓库"):
                    # 仓库参照若是简单列表：截屏识别参照按钮动作文字再点（不点字段标签），找不到回退锚点
                    self._vision_click(["打开", "选择", "参照", "…", "..."], anchor=anch["warehouse_open"],
                                       hwnd=doc.NativeWindowHandle, label="补平仓库参照",
                                       retries=0, settle=False)
                    self._wait_popup(2.0)
                    cell = self._pick_from_ref_popup(self._topmost_popup(), wh_target)
                    if cell:
                        l, t, r, b = cell.get("rect"); pyautogui.doubleClick((l + r) // 2, (t + b) // 2); time.sleep(0.7)
        # 部门/领用人（若模板有）
        for aid, key, default, label in (("tDep", "dept", "生产部", "领用部门"),
                                         ("tDepStaff", "receiver", "华恒生产部", "领用人")):
            c = self._doc_ctrl(doc, aid)
            if c is None:
                continue
            target = str(fixed.get(key) or default).strip()
            cur = self._ctrl_value(c)
            if self._norm_txt(cur) != self._norm_txt(target):
                self._pick_ref_field_uia(doc, aid, target, label)
        # 操作人
        self._pick_adjust_operator(anch)
        # 出库/入库类型
        want_type = "其他出库" if kind == "outbound" else "其他入库"
        typ_c = None
        for aid in ("tBusType", "tOutType", "tInType", "tType"):
            c = self._doc_ctrl(doc, aid)
            if c is not None:
                typ_c = c; break
        cur_t = self._ctrl_value(typ_c) if typ_c is not None else ""
        if want_type not in cur_t and "2003" not in cur_t and "1003" not in cur_t:
            self._pick_adjust_type(anch, kind)
            cur_t = self._ctrl_value(typ_c) if typ_c is not None else ""
        print(f"  [表头] 仓库={self._ctrl_value(self._doc_ctrl(doc, 'tWare')) or '(默认)'} "
              f"操作人={self._ctrl_value(self._doc_ctrl(doc, 'tUser')) or '(旧模板无ID)'} "
              f"类型={cur_t or want_type}")
        self._shot(f"adjust_{kind}_header")

    def _pick_adjust_type(self, anch: dict, kind: str):
        import pyautogui
        if kind == "inbound":
            type_open = anch["in_type_open"]
            target_code = anch.get("in_type_adjust")
            type_list = anch.get("in_type_list", {})
        else:
            type_open = anch["out_type_open"]
            target_code = anch.get("out_type_adjust")
            type_list = anch.get("out_type_list", {})
        # 类型参照：截屏识别参照按钮动作文字再点（不点字段标签、避免误点类型文本），找不到回退原锚点
        type_label = "入库类型" if kind == "inbound" else "出库类型"
        self._vision_click(["打开", "选择", "参照", "…", "..."], anchor=type_open,
                           hwnd=getattr(self.adjust_doc, "NativeWindowHandle", None),
                           label="补平类型参照", retries=0, settle=False)
        if not self._wait_popup(2.0):
            raise RuntimeError("类型参照弹窗未弹出")
        popup = self._topmost_popup()
        rows = self._popup_rows(popup) if popup else []
        hit = None
        for i, r in enumerate(rows):
            code = str(r.get("编号", {}).get("value") or "").strip()
            if code == str(target_code):
                hit = i; break
        if hit is None:
            codes = list(type_list.keys())
            hit = codes.index(target_code) if target_code in codes else None
        if hit is None:
            raise RuntimeError(f"类型参照未找到 {target_code}：{[list(r) for r in rows]}")
        self._dblclick_row(popup, hit)
        self._wait_popup_close(1.5)
        print(f"  类型已选：{target_code} {type_list.get(target_code, '')}")

    @staticmethod
    def _row_batch(r: dict) -> str:
        """取行内批号（兼容弹窗列名『批号/批次』两种写法），归一化后返回。"""
        cell = r.get("批号") or r.get("批次") or {}
        if isinstance(cell, dict):
            cell = cell.get("value")
        return re.sub(r"\s+", "", str(cell or "")).upper()

    def _match_inventory(self, rows: list, item: dict):
        """按批号+等级(+规格/品牌)匹配存货行；唯一命中返回行索引，歧义/未命中返回 None。"""
        batch = self._norm(item["batch_no"])
        grade = item.get("grade", "")
        spec = item.get("spec", "")
        brand = item.get("brand", "")
        exact, loose = [], []
        for i, r in enumerate(rows):
            if self._row_batch(r) != batch:
                continue
            g_ok = self._grade_eq(grade, r.get("等级", {}).get("value")) if grade else True
            rv_spec = self._norm(r.get("规格", {}).get("value"))
            rv_brand = self._norm(r.get("品牌", {}).get("value"))
            s_ok = (not spec) or self._norm(spec) in rv_spec or rv_spec in self._norm(spec)
            b_ok = (not brand) or self._norm(brand) in rv_brand or rv_brand in self._norm(brand)
            if g_ok and s_ok and b_ok:
                exact.append(i)
            elif g_ok:
                loose.append(i)
        if len(exact) == 1:
            return exact[0]
        if exact:
            # 同批号多档（如 A / AA / 试AA 三行）：先按等级字面完全相同的挑，唯一才用
            lit = [i for i in exact
                   if self._norm(rows[i].get("等级", {}).get("value")) == self._norm(grade)]
            if len(lit) == 1:
                return lit[0]
            return None  # 仍多档，歧义交人工
        if len(loose) == 1:
            return loose[0]
        if loose:
            lit = [i for i in loose
                   if self._norm(rows[i].get("等级", {}).get("value")) == self._norm(grade)]
            if len(lit) == 1:
                return lit[0]
        return None

    @_tuned_step("detail_add")
    def add_adjust_detail(self, item: dict):
        self._t_sleep("detail_add")
        import pyautogui, pyperclip
        self._assert_adjust_amount(item)
        anch = self.adjust_anch
        pop = anch["detail_popup"]

        # 1) 明细新增 → 存货弹窗：先截屏识别明细区【新增】按钮（近原锚点优先），位置变了也能找到
        self._vision_click(["新增"], anchor=anch["detail_add"],
                           hwnd=getattr(self.adjust_doc, "NativeWindowHandle", None),
                           label="补平明细新增", retries=1, prefer="bottom", settle=False)
        if not self._wait_popup(3.0):
            raise RuntimeError("未弹出存货明细窗")
        popup = self._topmost_popup()

        # 2) 搜批号（UIA 聚焦搜索框，回读校验，避免焦点落空导致列表未过滤）
        self._popup_filter_text(popup, item["batch_no"], pop["search_btn"])

        # 等搜索结果里出现目标批号行
        def _rows_have_batch():
            rs = self._popup_rows(popup)
            return any(self._row_batch(r) == self._norm(item["batch_no"]) for r in rs)
        self._wait(_rows_have_batch, 2.0)

        rows = self._popup_rows(popup)
        hit = self._match_inventory(rows, item)
        if hit is None:
            self._shot("adjust_match_fail")
            seen = [{k: (v.get("value") if isinstance(v, dict) else None) for k, v in r.items()} for r in rows]
            self.warnings.append(
                f"批号 {item['batch_no']}（等级 {item.get('grade','')}）在 POC 存货参照未唯一匹配，"
                f"本条跳过，请人工核实。可见行：{seen}")
            # 关闭参照弹窗，不中断整批补平
            try:
                btn = self._popup_btn(popup, "关闭", pop["close_btn"])
                if btn:
                    pyautogui.click(*btn)
                time.sleep(0.3)
            except Exception:
                self._wait_popup_close(1.0)
            return False

        # 3) 勾选该行 → 确认带回
        self._check_row(popup, hit); time.sleep(0.25)
        confirm = self._popup_btn(popup, "确认", pop["confirm_btn"])
        if confirm:
            pyautogui.click(*confirm)
        self._wait_popup_close(2.0)

        # 4) 新增行加入明细表：滚到底→点末行→OCR 确认『记录 X of N』恰好 +1→确认末行批号/规格/等级，
        #    再用 UIA 定位单元格填件数/重量并逐格回读（禁止固定坐标/固定行号）。
        self._force_front(self.adjust_doc.NativeWindowHandle, maximize=False)
        time.sleep(0.3)
        grid = self._make_grid(print, win=self.adjust_doc)
        expected = int(getattr(self, "_adjust_total", 0) or 0) + 1
        cur = total = None
        raw = ""
        for _try in range(6):
            cur, total, raw = grid.goto_bottom_focus_last(expect_total=expected)
            if total is not None and total == expected:
                break
            time.sleep(0.45)
        if total is None:
            raise RuntimeError(f"明细新增后无法读取底部『记录 X of N』（OCR：{raw}）")
        if total != expected:
            raise RuntimeError(
                f"明细新增后记录数未加 1：底部显示 记录{cur}of{total}，应为 {expected}；"
                f"批号 {item['batch_no']} 可能未成功带入")
        self._adjust_total = total
        idx, bottom_vals = self._locate_bottom_target(grid, item)
        if idx is None:
            _bp = self._row_identity_problems(bottom_vals, item) if bottom_vals else ["底行未读到任何单元格"]
            raise RuntimeError(
                f"明细新增行身份不符：底行批号={self._row_col(bottom_vals, '批号', '批次') or '空'}，"
                f"清单批号={item['batch_no']} 等级={item.get('grade', '')}；差异：{'；'.join(_bp) or '未读到底行'}；已停止该条")
        self._adjust_line += 1
        print(f"  [补平明细] 记录计数 {cur}/{total}，末行批号={item['batch_no']} 确认，填件数/重量…")
        self._fill_detail_qty(item)
        # 补平单（领用/其他出库）同样逐行确认货位，空货位会拦住审核
        self._ensure_outbound_row_slot(item, self._adjust_line, print, kind="adjust",
                                        win=getattr(self, "adjust_doc", None))
        self._shot(f"adjust_line_{self._adjust_line}_{item['batch_no']}")
        wt_note = "定重·重量按系统带出" if item.get("fixed_weight") else f"清单重量={item['weight']}"
        print(f"  补平明细 {self._adjust_line}：批号={item['batch_no']} 等级={item.get('grade','')} "
              f"件数={item['pieces']}（{wt_note}）")
        return True

    def _fill_detail_qty(self, item: dict):
        """填当前补平单最后一行（兼容旧调用名）；实现走 fill_current_last_row 逐格回读+重填。"""
        return self.fill_current_last_row(
            item, int(getattr(self, "_adjust_line", 0) or 0), print,
            weight_only=bool(item.get("weight_only")),
            fixed_weight=bool(item.get("fixed_weight")), kind="adjust",
            win=getattr(self, "adjust_doc", None))

    def review_adjust_doc(self, items: list, log=print) -> dict:
        """其他出库(调减)单保存前整单复核（同领用出库：行数/逐行/合计）。"""
        res = self.review_outbound_doc(items, log=log, is_adjust=True,
                                       win=getattr(self, "adjust_doc", None))
        return res

    @_tuned_step("save_click")
    def save_adjust(self):
        self._t_sleep("save_click")
        if not self.cfg["save_document"]:
            print("[跳过] 未开启保存，补平单保持草稿。")
            return
        missing, values = self.validate_adjust_header(getattr(self, "adjust_kind", "outbound"))
        if missing:
            detail = "、".join(str(x) if "(" in str(x) else f"{x}={values.get(x, '') or '空'}" for x in missing)
            raise RuntimeError(f"补平单表头必填项不完整：{detail}；已禁止保存/审核")
        if getattr(self, "_outbound_require_review", False) and not getattr(self, "_outbound_review_ok", False):
            raise RuntimeError("补平单保存前整单复核未通过（行数或合计/逐行比对不符），已禁止保存/审核")
        self._assert_adjust_date("保存前")
        self._click_toolbar_button("保存", "toolbar_save")
        time.sleep(1.0)
        self._shot("adjust_saved")
        no = ""
        try:
            no = self.read_adjust_doc_no() or ""
        except Exception:
            no = ""
        print(f"[已保存] 补平单为待审核状态，单号={no or '(未读到)'}。")

    @_tuned_step("approve_click")
    def approve_adjust(self):
        self._t_sleep("approve_click")
        if not self.cfg["approve_document"]:
            return
        missing, values = self.validate_adjust_header(getattr(self, "adjust_kind", "outbound"))
        if missing:
            detail = "、".join(str(x) if "(" in str(x) else f"{x}={values.get(x, '') or '空'}" for x in missing)
            raise RuntimeError(f"补平单表头必填项不完整：{detail}；已禁止审核")
        if getattr(self, "_outbound_require_review", False) and not getattr(self, "_outbound_review_ok", False):
            raise RuntimeError("补平单保存前整单复核未通过，已禁止审核")
        self._assert_adjust_date("审核前")
        self._approve_and_verify("补平单", win=getattr(self, "adjust_doc", None),
                                  anc_key="toolbar_approve", shot_tag="adjust_approved")

    def close_adjust_doc(self):
        doc = getattr(self, "adjust_doc", None)
        if doc and doc.NativeWindowHandle:
            ctypes.windll.user32.PostMessageW(doc.NativeWindowHandle, 0x0010, 0, 0)
            time.sleep(0.6)

    def read_doc_no(self, win=None) -> str:
        """读单据窗的『单号』（保存后才有）；读不到返回 ""。"""
        try:
            doc = win if win is not None else self._doc_win()
        except Exception:
            doc = win
        if doc is None:
            return ""
        for cid in ("tCode", "tDocNo", "tBillNo", "tNo"):
            try:
                c = doc.Control(searchDepth=14, AutomationId=cid)
                if not c.Exists(0.2):
                    continue
                try:
                    v = c.GetValuePattern().Value
                except Exception:
                    v = ""
                if not v:
                    v = getattr(c, "Name", "") or ""
                v = str(v).strip()
                if v:
                    return v
            except Exception:
                continue
        return ""

    def read_adjust_doc_no(self) -> str:
        """读当前补平单据窗的『单号』（保存后才有）；读不到返回 ""。"""
        doc = getattr(self, "adjust_doc", None)
        if doc is None:
            return ""
        return self.read_doc_no(doc)

    def _close_win(self, hwnd):
        try:
            ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)
        except Exception:
            pass
        time.sleep(0.4)

    def close_doc(self):
        if self.doc_hwnd:
            self._close_win(self.doc_hwnd)
            self.doc_hwnd = None

    def discard_doc(self):
        """关闭当前单据且绝不保存：WM_CLOSE 后若弹保存确认，明确点『否/不保存/放弃』。"""
        h = getattr(self, "doc_hwnd", None)
        if not h:
            return
        try:
            self._close_win(h)
        except Exception:
            pass
        time.sleep(0.7)
        # 只枚举顶层窗口/主窗直接子窗，避免对整棵 POC UIA 树反复深搜导致长时间卡住
        for _ in range(3):
            clicked = False
            cands = []
            try:
                for w in self.ua.GetRootControl().GetChildren():
                    try:
                        if w.ProcessId == self.main.ProcessId and w.NativeWindowHandle not in (self.main.NativeWindowHandle, h):
                            cands.append(w)
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                for w in self.main.GetChildren():
                    try:
                        cands.append(w)
                    except Exception:
                        pass
            except Exception:
                pass
            for w in cands[:16]:
                for label in ("否", "不保存", "放弃", "不保存(N)"):
                    try:
                        btn = w.ButtonControl(searchDepth=5, Name=label)
                        if btn.Exists(0.15):
                            try:
                                btn.GetInvokePattern().Invoke()
                            except Exception:
                                btn.Click()
                            clicked = True
                            break
                    except Exception:
                        pass
                if clicked:
                    break
            if clicked:
                time.sleep(0.35)
                break
            break
        try:
            self.doc_hwnd = None
        except Exception:
            pass

    def _list_doc_rows_for(self, list_name: str) -> list:
        """枚举指定列表可视行，返回 [{row, doc_no, batch, pieces, weight, status, supplier, detail_rect}]。"""
        child = self._find_mdi_child(list_name) or self.main
        if child is None:
            return []
        raw = {}

        def walk(x, d=0):
            if d > 14:
                return
            try:
                if x.ControlTypeName == "DataItemControl":
                    m = re.match(r"^(.+?)\s*row\s*(\d+)\s*$", (x.Name or "").strip())
                    if m:
                        col, rn = m.group(1).strip(), int(m.group(2))
                        try:
                            val = x.GetValuePattern().Value
                        except Exception:
                            val = None
                        raw.setdefault(rn, {})[col] = {"value": val, "rect": x.BoundingRectangle}
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(child)
        rows = []
        for rn, cols in raw.items():
            def g(col):
                v = cols.get(col, {})
                return v.get("value"), v.get("rect")
            doc_no, _ = g("单据号")
            batch, _ = g("批号")
            pieces, _ = g("件数")
            weight, _ = g("重量")
            status, _ = g("单据状态")
            supplier, _ = g("供应商")
            _, detail_rect = g("详情")
            rows.append({"row": rn, "doc_no": doc_no, "batch": batch,
                         "pieces": self._to_float(pieces), "weight": self._to_float(weight),
                         "status": status, "supplier": supplier, "detail_rect": detail_rect})
        return rows

    def _click_list_query(self, list_name: str, wait: float = 1.5) -> bool:
        """点列表页签工具栏的【查询】刷新数据（已打开的页签切回来不会自动重查）。
        优先用 UIA 找 ButtonControl(Name='查询') 取真实坐标，失败不抛异常。"""
        try:
            import pyautogui
            child = self._find_mdi_child(list_name) or self.main
            if child is None:
                return False
            hit = [None]
            def walk(x, d=0):
                if d > 12 or hit[0] is not None:
                    return
                try:
                    if x.ControlTypeName == "ButtonControl" and (x.Name or "").strip() == "查询":
                        r = x.BoundingRectangle
                        if r and r.right > r.left and r.bottom > r.top:
                            hit[0] = ((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                            return
                    for ch in x.GetChildren():
                        walk(ch, d + 1)
                except Exception:
                    pass
            walk(child)
            if hit[0] is None:
                # UIA 没枚举到按钮矩形：截屏识别列表窗里的【查询】按钮再点击，位置变了也能找到
                if self._vision_click(["查询", "搜索"], hwnd=child.NativeWindowHandle,
                                      label=f"列表查询_{list_name}", retries=1, prefer="top", settle=False):
                    time.sleep(wait)
                    return True
                print(f"  [列表刷新] {list_name} 未找到【查询】按钮，按当前列表内容读取")
                return False
            pyautogui.click(*hit[0])
            time.sleep(wait)
            return True
        except Exception as e:
            print(f"  [列表刷新] {list_name} 点【查询】失败: {type(e).__name__}: {e}")
            return False

    def list_unapproved_adjust(self, kind: str) -> dict:
        """开单前防重：查『原料其它入库列表/原料其它出库列表』里同方向的未审核单明细。
        返回 {批号(upper): [{"doc_no","status","pieces"}, ...]}。
        状态含『审核通过/已审/作废/关闭/删除』的视为已完结，不计入；空状态也按未审核处理（宁可多拦）。
        读取失败返回 {}（不阻塞流程，由调用方记日志）。"""
        is_in = kind == "inbound"
        list_name = "原料其它入库列表" if is_in else "原料其它出库列表"
        try:
            self.ensure_list_page(list_name, timeout=self.LIST_PAGE_READY_TIMEOUT,
                                  retries=self.LIST_PAGE_READY_RETRIES, allow_reuse=False,
                                  log=self._ensure_log(), raise_on_fail=True)
            child = self._find_mdi_child(list_name) or self.main
            if child is not None:
                self._force_front(child.NativeWindowHandle, maximize=False)
                time.sleep(0.2)
            rows = self._list_doc_rows_for(list_name)
        except Exception as e:
            print(f"  [防重] 读取 {list_name} 失败: {type(e).__name__}: {e}")
            return {}
        out = {}
        for r in rows:
            b = self._norm_batch(r.get("batch"))
            if not b:
                continue
            st = str(r.get("status") or "").strip()
            if any(k in st for k in ("审核通过", "已审", "作废", "关闭", "删除")):
                continue
            out.setdefault(b, []).append({
                "doc_no": str(r.get("doc_no") or "").strip(),
                "status": st or "未审核(空状态)",
                "pieces": r.get("pieces"),
            })
        return out

    def list_existing_docs(self, direction: str, refresh: bool = True) -> list:
        """开单前查重（断点续跑防重）：读取指定方向列表里已存在的单据行（不限审核状态，排除作废/删除/关闭）。
        direction: 'out'(领用出库) / 'adjust_out'(其他出库调减) / 'adjust_in'(其他入库补入) / 'in'(采购入库)
        返回 [{"batch","doc_no","status","pieces","weight"}]；读取失败返回 []。"""
        d = str(direction or "out").lower()
        if d in ("in", "purchase", "purchase_in"):
            list_name = "原料采购入库列表"
        elif d in ("adjust_in", "other_in", "补入"):
            list_name = "原料其它入库列表"
        elif d in ("adjust_out", "other_out", "调减"):
            list_name = "原料其它出库列表"
        else:
            list_name = str(self.cfg.get("list_window_name") or "原料领用出库列表")
        # 先确保列表页就绪（含标题/行数稳定/查询结束）；未就绪抛 ListPageNotReadyError 中止，不读空列表
        self.ensure_list_page(list_name, timeout=self.LIST_PAGE_READY_TIMEOUT,
                              retries=self.LIST_PAGE_READY_RETRIES, allow_reuse=not refresh,
                              log=self._ensure_log(), raise_on_fail=True)
        try:
            child = self._find_mdi_child(list_name) or self.main
            if child is not None:
                self._force_front(child.NativeWindowHandle, maximize=False)
                time.sleep(0.2)
            # ensure 内已点过【查询】并等待「行数稳定 + 查询结束」；这里不再重复查询
            rows = self._list_doc_rows_for(list_name)
        except ListPageNotReadyError:
            raise
        except Exception as e:
            print(f"  [查重] 读取 {list_name} 失败: {type(e).__name__}: {e}")
            return []
        out = []
        for r in rows:
            b = self._norm_batch(r.get("batch"))
            if not b:
                continue
            st = str(r.get("status") or "").strip()
            if any(k in st for k in ("作废", "删除", "关闭")):
                continue
            out.append({
                "batch": b,
                "doc_no": str(r.get("doc_no") or "").strip(),
                "status": st or "未审核(空状态)",
                "pieces": r.get("pieces"),
                "weight": r.get("weight"),
            })
        return out

    def read_adjust_details(self, kind: str) -> list:
        """回读其他入库(补入)/其他出库(调减)列表今日单据明细，供录后核对。
        返回 [{batch, grade, pieces, weight, doc_no, status}]。"""
        import pyautogui
        list_name = "原料其它入库列表" if kind == "inbound" else "原料其它出库列表"
        doc_title = "原料入库-其他" if kind == "inbound" else "原料出库-其他"
        self.ensure_list_page(list_name, timeout=self.LIST_PAGE_READY_TIMEOUT,
                              retries=self.LIST_PAGE_READY_RETRIES, allow_reuse=False,
                              log=self._ensure_log(), raise_on_fail=True)
        child = self._find_mdi_child(list_name) or self.main
        if child is not None:
            self._force_front(child.NativeWindowHandle, maximize=False)
            time.sleep(0.2)
        rows = self._list_doc_rows_for(list_name)
        details, seen = [], set()
        for r in rows:
            doc_no = str(r.get("doc_no") or "").strip()
            if not doc_no or doc_no in seen:
                continue
            seen.add(doc_no)
            rect = r.get("detail_rect")
            if rect is None:
                continue
            pyautogui.click((rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2)
            h = None
            for _w in range(12):          # 单据窗打开可能需 2~3 秒，轮询等待
                time.sleep(0.3)
                h = self._find_child_hwnd(doc_title)
                if h:
                    break
            if not h:
                continue
            time.sleep(0.3)
            self.doc_hwnd = h
            for cols in self._detail_cells().values():
                b = cols.get("批号", {}).get("value")
                if not b or not str(b).strip():
                    continue
                details.append({
                    "batch": self._norm(b),
                    "grade": str(cols.get("等级", {}).get("value") or "").strip(),
                    "pieces": self._to_float(cols.get("件数", {}).get("value")),
                    "weight": self._to_float(cols.get("重量", {}).get("value")),
                    "doc_no": doc_no,
                    "status": str(r.get("status") or ""),
                })
            self.close_doc()
            time.sleep(0.4)
        return details

    def _wait_doc_hwnd(self, timeout=3.5):
        """等单据窗打开（轮询）：首次点详情可能因列表刚激活/焦点未落而慢半拍，不能只看一眼就跳过。"""
        end = time.time() + float(timeout)
        while True:
            try:
                h = self._find_child_hwnd(self.DOC_TITLE)
            except Exception:
                h = None
            if h:
                return h
            if time.time() >= end:
                return None
            time.sleep(0.25)

    def _open_doc_from_list_row(self, r, attempts=2, wait_each=3.5, log=None):
        """从列表行点击『详情』打开单据窗：每行最多重试 attempts 次，每次重读行矩形再点，
        避免首行因焦点/加载慢没开出单据窗就被静默跳过（导致回读漏单、界面误标「新增」）。"""
        import pyautogui
        rows_fn = getattr(self, "_list_doc_rows", None)
        for i in range(max(1, int(attempts))):
            rect = r.get("detail_rect")
            if rect is None:
                return None
            try:
                self._force_front(self.main.NativeWindowHandle, maximize=True)
                time.sleep(0.15)
                child = self._find_mdi_child(self.LIST_NAME) or self.main
                if child is not None and int(getattr(child, "NativeWindowHandle", 0) or 0):
                    self._force_front(child.NativeWindowHandle, maximize=False)
                    time.sleep(0.25)
            except Exception:
                pass
            pyautogui.click((rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2)
            h = self._wait_doc_hwnd(timeout=wait_each)
            if h:
                self.doc_hwnd = h
                try:
                    self._force_front(h, maximize=False)
                    time.sleep(0.25)
                except Exception:
                    pass
                return h
            if log:
                log(f"[回读] 单据 {r.get('doc_no', '')} 第 {i + 1}/{attempts} 次点『详情』未打开单据窗"
                    + ("，重试…" if i + 1 < attempts else ""))
            time.sleep(0.5)
            # 重试前按单号重读一次列表行矩形（列表可能刷新/滚动导致坐标变化）
            if callable(rows_fn):
                try:
                    for rr in rows_fn() or []:
                        if str(rr.get("doc_no") or "").strip() == str(r.get("doc_no") or "").strip():
                            r = rr
                            break
                except Exception:
                    pass
        return None

    # ==================== 列表截图 OCR 核对（主通道）+ 逐行详情回退 ====================
    @staticmethod
    def _uia_ctrl_str(c):
        if c is None:
            return ""
        for fn in ("GetValuePattern", "GetLegacyIAccessiblePattern"):
            try:
                v = getattr(c, fn)().Value
                if v not in (None, ""):
                    return str(v).strip()
            except Exception:
                pass
        try:
            return str(c.Name or "").strip()
        except Exception:
            return ""

    @staticmethod
    def _uia_find(root, pred, max_depth=10):
        """深度优先查 UIA 树（跳过 DataItem/HeaderItem 子节点，速度优先）。"""
        stack = [(root, 0)]
        while stack:
            x, d = stack.pop()
            try:
                if pred(x):
                    return x
                if d < max_depth and x.ControlTypeName not in ("DataItemControl", "HeaderItemControl"):
                    kids = x.GetChildren()
                    for ch in reversed(kids):
                        stack.append((ch, d + 1))
            except Exception:
                continue
        return None

    def _list_child_window(self, list_name=None):
        try:
            child = self._find_mdi_child(list_name or self.LIST_NAME)
        except Exception:
            child = None
        return child

    def _list_grid_parts(self, win):
        """读取列表网格几何（全部换算为相对窗口左上角的像素坐标）。
        返回 {win_rect, header, data, footer, columns, footer_cells}；失败返回 None。"""
        if win is None:
            return None
        try:
            import win32gui
            L, T, R, B = win32gui.GetWindowRect(win.NativeWindowHandle)
        except Exception:
            return None
        grid = self._uia_find(win, lambda x: x.ControlTypeName == "TableControl"
                              and (x.AutomationId or "") == "gridControlIn", max_depth=8)
        if grid is None:
            try:
                grid = win.TableControl(searchDepth=8, AutomationId="gridControlIn")
                if not grid.Exists(0.2):
                    grid = None
            except Exception:
                grid = None
        root = grid if grid is not None else win
        hp = self._uia_find(root, lambda x: x.ControlTypeName == "CustomControl"
                            and (x.Name or "").strip() == "表头面板", max_depth=6)
        dp = self._uia_find(root, lambda x: x.ControlTypeName == "CustomControl"
                            and (x.Name or "").strip() == "数据面板", max_depth=6)
        fp = self._uia_find(root, lambda x: x.ControlTypeName == "CustomControl"
                            and (x.Name or "").strip() == "Footer Panel", max_depth=6)
        if fp is None or (hp is None and dp is None):
            return None
        try:
            fr = fp.BoundingRectangle
            footer_rect = (fr.left - L, fr.top - T, fr.right - L, fr.bottom - T)
        except Exception:
            footer_rect = None
        header_rects = []
        if hp is not None:
            try:
                for ch in hp.GetChildren():
                    try:
                        nm = (ch.Name or "").strip()
                        r = ch.BoundingRectangle
                        if nm and r and r.right > r.left:
                            header_rects.append((nm, r.left - L, r.right - L))
                    except Exception:
                        pass
            except Exception:
                pass
        columns = __import__("poc_list_ocr").match_header_columns(header_rects)
        # 数据区：数据面板矩形（剔除表头/合计栏）
        data_rect = None
        if dp is not None:
            try:
                dr = dp.BoundingRectangle
                data_rect = (max(0, dr.left - L), max(0, dr.top - T), dr.right - L, dr.bottom - T)
            except Exception:
                data_rect = None
        if data_rect is None and footer_rect:
            hy = 197
            data_rect = (0, min(hy + 22, footer_rect[1]), R - L, footer_rect[1])
        footer_cells = {}
        if fp is not None:
            try:
                for ch in fp.GetChildren():
                    try:
                        nm = (ch.Name or "").strip()
                        if nm in ("件数", "重量"):
                            r = ch.BoundingRectangle
                            footer_cells[nm] = {
                                "ctrl": ch,
                                "rect": (r.left - L, r.top - T, r.right - L, r.bottom - T),
                            }
                    except Exception:
                        pass
            except Exception:
                pass
        return {"win_rect": (L, T, R, B), "w": R - L, "h": B - T,
                "header": header_rects, "data_rect": data_rect, "footer_rect": footer_rect,
                "columns": columns, "footer_cells": footer_cells}

    def read_list_query_conditions(self, win, expected_date="", expected_warehouse=""):
        """确认列表查询条件：仓库、日期区间（SDate~EDate）、全部单据页签。返回 {ok, ...problems}。"""
        problems = []
        warehouse = start = end = ""
        all_docs = False
        try:
            grp = self._uia_find(win, lambda x: x.ControlTypeName == "PaneControl"
                                 and ((x.Name or "").strip() == "groupControl3"
                                      or (x.AutomationId or "") == "groupControl3"), max_depth=6)
            if grp is not None:
                kids = []
                try:
                    kids = grp.GetChildren()
                except Exception:
                    pass
                for ch in kids:
                    try:
                        t = ch.ControlTypeName
                        nm = (ch.Name or "").strip()
                        if (ch.AutomationId or "") == "tWare" or nm == "仓      库:":
                            if (ch.AutomationId or "") == "tWare":
                                warehouse = self._uia_ctrl_str(ch)
                        if (ch.AutomationId or "") in ("SDate", "EDate"):
                            v = self._uia_ctrl_str(ch)
                            if (ch.AutomationId or "") == "SDate":
                                start = v
                            else:
                                end = v
                    except Exception:
                        pass
        except Exception:
            pass
        # 页签：全部单据
        try:
            tab = self._uia_find(win, lambda x: x.ControlTypeName == "TabItemControl"
                                 and (x.Name or "").strip() == "全部单据", max_depth=8)
            pane = self._uia_find(win, lambda x: x.ControlTypeName == "PaneControl"
                                  and (x.Name or "").strip() == "全部单据"
                                  and (x.AutomationId or "") == "xtraTabPage1", max_depth=8)
            if tab is not None:
                try:
                    all_docs = bool(tab.GetSelectionItemPattern().IsSelected)
                except Exception:
                    all_docs = pane is not None
            else:
                all_docs = pane is not None
        except Exception:
            all_docs = False
        if not warehouse:
            problems.append("仓库未选择")
        elif expected_warehouse and warehouse.strip() != expected_warehouse.strip() \
                and expected_warehouse.strip() not in warehouse and warehouse not in expected_warehouse:
            problems.append(f"仓库={warehouse}，期望={expected_warehouse}")
        if not start or not end:
            problems.append("日期区间为空")
        elif expected_date and (start[:10] != expected_date[:10] or end[:10] != expected_date[:10]):
            problems.append(f"日期区间={start}~{end}，期望={expected_date}")
        if not all_docs:
            problems.append("未选中『全部单据』页签")
        return {"ok": not problems, "warehouse": warehouse, "start": start, "end": end,
                "all_docs": all_docs, "problems": problems}

    def _list_row_signature(self, list_name=None):
        try:
            rows = self._list_doc_rows(list_name or self.LIST_NAME)
            return tuple((str(r.get("doc_no") or ""), str(r.get("batch") or ""),
                          r.get("pieces"), r.get("weight")) for r in rows)
        except Exception:
            return ()

    def _list_scroll_btn(self, win, name):
        """找列表网格滚动条上的『上一页/下一页/上一行/向下一行』按钮。"""
        if win is None:
            return None
        grid = self._uia_find(win, lambda x: x.ControlTypeName == "TableControl"
                              and (x.AutomationId or "") == "gridControlIn", max_depth=8)
        if grid is None:
            return None
        found = []

        def walk(x, d=0):
            if d > 10 or found:
                return
            try:
                if x.ControlTypeName == "ScrollBarControl":
                    for k in x.GetChildren():
                        try:
                            if k.ControlTypeName == "ButtonControl" and (k.Name or "").strip() == name:
                                r = k.BoundingRectangle
                                if r and r.right > r.left and r.bottom > r.top:
                                    found.append(k)
                                    return
                        except Exception:
                            pass
                if not found:
                    for ch in x.GetChildren():
                        walk(ch, d + 1)
            except Exception:
                pass
        walk(grid)
        return found[0] if found else None

    def _list_scroll_click(self, win, action="down", wait=0.5):
        """在列表网格上点滚动按钮翻一页（need POC 前台）。返回是否点击成功。"""
        names = ("下一页", "向下一行") if action == "down" else ("上一页", "上一行")
        import pyautogui
        for nm in names:
            b = self._list_scroll_btn(win, nm)
            if b is None:
                continue
            try:
                self._force_front(self.main.NativeWindowHandle, maximize=True)
                time.sleep(0.12)
                if int(getattr(win, "NativeWindowHandle", 0) or 0) != int(getattr(self.main, "NativeWindowHandle", 0) or 0):
                    self._force_front(win.NativeWindowHandle, maximize=False)
                time.sleep(0.18)
                r = b.BoundingRectangle
                pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                time.sleep(wait)
                return True
            except Exception:
                continue
        return False

    def _list_scroll_to_top(self, win, log=None, max_steps=40):
        before_all = self._list_row_signature()
        for _ in range(max_steps):
            b = self._list_scroll_btn(win, "上一页") or self._list_scroll_btn(win, "上一行")
            if b is None:
                break
            before = self._list_row_signature()
            if not self._list_scroll_click(win, "up", wait=0.45):
                break
            after = self._list_row_signature()
            if after == before:
                # 首次点击可能因窗口刚激活落空，补点一次再判
                if self._list_scroll_click(win, "up", wait=0.5):
                    after2 = self._list_row_signature()
                    if after2 != before:
                        continue
                if log:
                    log(f"[列表OCR] 向上翻页无变化，已停在首屏")
                break
        return self._list_row_signature() == before_all or True

    def _list_scroll_page_down(self, win):
        before = self._list_row_signature()
        for wait in (0.45, 0.6):
            if self._list_scroll_click(win, "down", wait=wait) and self._list_row_signature() != before:
                return True
            self._list_scroll_click(win, "down", wait=wait)
            if self._list_row_signature() != before:
                return True
        return False

    def _list_footer_totals(self, parts, image=None, log=None):
        """底部合计行件数/重量：优先 UIA 合计栏精确值，缺失时 OCR 合计栏单元格兜底。"""
        import poc_list_ocr as lo
        out = {"pieces": None, "weight": None, "source": ""}
        src = []
        for key, label in (("pieces", "件数"), ("weight", "重量")):
            cell = (parts.get("footer_cells") or {}).get(label)
            if not cell:
                continue
            v = self._uia_ctrl_str(cell.get("ctrl"))
            try:
                s = re.sub(r"[,\s，]", "", str(v or ""))
                if re.fullmatch(r"-?\d+(?:\.\d+)?", s):
                    out[key] = float(s)
                    src.append(f"{label}=UIA")
                    continue
            except Exception:
                pass
            if image is not None:
                try:
                    texts = lo.ocr_strip(image, cell["rect"])
                    for t, _c in texts:
                        val, _cc, _corr, _note = lo.parse_number(t, 1.0)
                        if val is not None:
                            out[key] = val
                            src.append(f"{label}=OCR")
                            break
                except Exception:
                    pass
        out["source"] = ",".join(src)
        return out

    def scan_list_ocr(self, expected_batches=None, expected_date="", expected_warehouse="",
                      keep_screens=False, on_doubt_shot=None, on_keep_shot=None,
                      run_id=None, log=None, skip_navigate=False):
        """列表截图 OCR 主通道：确认查询条件 → 整页截图（超一屏逐屏滚）→ 按列 OCR →
        去重合并 → 顶部总条数+底部合计行交叉校验。只做识别与校验，不点详情、不落盘成功截图。
        返回 {ok, rows, page, meta, error}。"""
        import poc_list_ocr as lo
        import inspect
        log = log or self._ensure_log()
        res = {"ok": False, "rows": [], "page": {}, "meta": {}, "error": ""}
        if not skip_navigate:
            try:
                self.navigate_to(self.LIST_NAME)
                time.sleep(1.0)
            except Exception as e:
                res["error"] = f"打开列表失败: {e}"
                return res
        else:
            time.sleep(0.4)
        child = self._list_child_window()
        if child is None:
            res["error"] = f"找不到列表窗『{self.LIST_NAME}』"
            return res
        try:
            self._force_front(self.main.NativeWindowHandle, maximize=True)
            time.sleep(0.12)
            child_h = int(getattr(child, "NativeWindowHandle", 0) or 0)
            if child_h != int(getattr(self.main, "NativeWindowHandle", 0) or 0):
                # 必须真正把目标页签切到最前，否则 PrintWindow(child) 会截到叠在上面的另一个列表内容（串表）
                activated = self._activate_mdi_child(child)
                if not activated:
                    try:
                        self._force_front(child_h, maximize=False)
                        time.sleep(0.3)
                        activated = self._mdi_child_is_front(child)
                    except Exception:
                        activated = False
                if not activated:
                    res["error"] = (f"目标列表页签『{self.LIST_NAME}』未能切到最前"
                                    "（当前前台是其它列表/窗口），已停止读取避免串表")
                    return res
            time.sleep(0.25)
        except Exception as e:
            res["error"] = f"激活列表页签失败: {type(e).__name__}: {e}"
            return res
        parts = self._list_grid_parts(child)
        if not parts:
            res["error"] = "列表网格结构未取到（表头/数据区/合计栏缺失）"
            return res
        cols = parts.get("columns") or {}
        missing_cols = [f for f in lo.REQUIRED_FIELDS if f not in cols]
        if missing_cols:
            res["error"] = f"表头缺少必要列：{','.join(missing_cols)}（已识别列={','.join(cols.keys())}）"
            return res
        q = self.read_list_query_conditions(child, expected_date=expected_date,
                                            expected_warehouse=expected_warehouse)
        meta = {"list_name": self.LIST_NAME, "query": q, "screens": 0,
                "doubt_shots": [], "kept_shots": [], "ocr_error": ""}
        res["meta"] = meta
        log(f"[列表OCR] {self.LIST_NAME} 查询条件：仓库={q.get('warehouse') or '空'} "
            f"日期={q.get('start') or '?'}~{q.get('end') or '?'} 全部单据={'是' if q.get('all_docs') else '否'}"
            + (f" ⚠ {'；'.join(q['problems'])}" if q.get("problems") else " ✓"))
        # 回到首屏，避免上次滚动位置导致漏行
        try:
            self._list_scroll_to_top(child, log=log)
        except Exception:
            pass
        parts = self._list_grid_parts(child) or parts
        cols = parts.get("columns") or cols
        data_rect = parts.get("data_rect")
        if not data_rect:
            res["error"] = "数据区坐标缺失"
            return res
        W, H = parts["w"], parts["h"]
        _, dy0, _, dy1 = data_rect
        # 先截首屏读顶部总计/底部记录数
        screens = []          # [(image, rows, err)]
        merged = []
        total_count = None
        top_texts, bottom_texts = [], []
        max_screens = 15
        last_sig = None
        try:
            for si in range(max_screens):
                try:
                    im = lo.capture_window_image(child.NativeWindowHandle)
                except Exception as e:
                    meta["ocr_error"] = f"窗口截图失败: {type(e).__name__}: {e}"
                    screens.append((None, [], meta["ocr_error"]))
                    break
                if si == 0:
                    try:
                        top_box = (0, max(0, dy0 - 108), min(W, 680), max(12, dy0 - 58))
                        top_texts = [t for t, _c in lo.ocr_strip(im, top_box)]
                    except Exception:
                        top_texts = []
                try:
                    try:
                        bot_box = (0, min(H - 4, (parts.get("footer_rect") or (0, dy1, 0, H))[3]),
                                   min(W, 420), H)
                        bottom_texts = [t for t, _c in lo.ocr_strip(im, bot_box)]
                    except Exception:
                        pass
                    col_items = lo.ocr_column_strips(im, cols, dy0 + 2, dy1 - 2)
                    rows_s = lo.group_rows(col_items, cols, known_batches=expected_batches,
                                           expected_date=expected_date)
                except Exception as e:
                    meta["ocr_error"] = f"第{si + 1}屏 OCR 失败: {type(e).__name__}: {e}"
                    screens.append((im, [], meta["ocr_error"]))
                    break
                prev_n = len(merged)
                merged = lo.merge_screen_rows(merged, rows_s)
                screens.append((im, rows_s, ""))
                if len(screens) >= 2:
                    # 释放前面已经确认无存疑的屏图像（保留到页级判定后统一释放也可以；多屏时省内存）
                    pass
                if si == 0:
                    tc, _t, _b, _raw = lo.parse_total_count(top_texts, bottom_texts)
                    # 首屏没读到总条数时保持 None，继续往下读底部『记录 X of Y』或翻页，绝不当作 0 行提前结束
                    if tc is not None:
                        total_count = tc
                    if q.get("problems") and not q.get("ok"):
                        # 查询条件不符时不翻页，避免读错范围；交给调用方整体回退详情
                        break
                if total_count is not None and len(merged) >= int(total_count):
                    break
                if total_count == 0:
                    break
                sig = self._list_row_signature()
                if sig is not None and last_sig is not None and sig == last_sig:
                    # 翻页后可见单据完全没变化：滚动已到底或失败，停止避免空转并交给整页校验兜底
                    break
                if not self._list_scroll_page_down(child):
                    if len(merged) <= prev_n:
                        break
                last_sig = sig
            meta["screens"] = len([s for s in screens if s[0] is not None])
        except Exception as e:
            meta["ocr_error"] = f"{type(e).__name__}: {e}"
            res["error"] = meta["ocr_error"]
        # 页级信息
        total2, top_t, bot_t, raw_cnt = lo.parse_total_count(top_texts, bottom_texts)
        if total_count is None:
            total_count = total2
        if total_count is None:
            total_count = 0
        q_problems = list(q.get("problems") or [])
        if top_t is not None and bot_t is not None and top_t != bot_t:
            # 顶部“入库单共计：N张”OCR 易误读（例如 8 读成 6）；底部“记录 X of Y”与可见行数/合计行一致时，
            # 以底部记录数+OCR行数+底部合计为准，不能因顶部误读把整页判失败拖入整页详情回读。
            log(f"[列表OCR] 提示：顶部总计 {top_t} 与底部记录总数 {bot_t} 不一致，"
                f"以底部记录总数 {bot_t}（与明细行/合计行交叉校验）为准")
        footer = self._list_footer_totals(parts, image=(screens[0][0] if screens else None), log=log)
        page = lo.summarize_page(merged, total_count, footer.get("pieces"), footer.get("weight"),
                                 query_problems=q_problems)
        page.update({"top_total": top_t, "bottom_total": bot_t, "count_text": raw_cnt,
                     "footer_source": footer.get("source", ""), "query": q})
        res["page"] = page
        res["rows"] = merged
        res["ok"] = not meta.get("ocr_error")
        # 日志：纯文本结果（不含图片）
        for r in merged:
            if r.get("fallback"):
                log(f"[列表OCR] 第{r.get('cy')}px行 {lo.row_brief(r)} → 回退详情（{','.join(r.get('fallback_reasons') or [])}）")
        log(f"[列表OCR] {self.LIST_NAME} 共截图 {meta['screens']} 屏，识别 {len(merged)} 行；"
            f"顶部总计={page.get('top_total')} 底部记录总数={page.get('bottom_total')}；"
            f"底部合计 件数={footer.get('pieces')} 重量={footer.get('weight')}（{footer.get('source') or '未读到'}）")
        if page.get("page_ok"):
            log(f"[列表OCR] 整页交叉校验通过：行数 {page['row_count']}={page['total_count']}，"
                f"合计件数 {page['sum_pieces']:g}={page['footer_pieces']}，"
                f"合计重量 {page['sum_weight']:g}={page['footer_weight']}")
        else:
            log(f"[列表OCR] ⚠ 整页交叉校验未通过：{'；'.join(page.get('problems') or [])}")
        # 截图处置：成功屏只在内存识别后销毁；存疑/识别失败屏落盘进错误包(30天)；开启开关才保留全部(7天)
        try:
            def _save_doubt(img, reason):
                if img is None or not callable(on_doubt_shot):
                    return
                try:
                    p = on_doubt_shot(img, reason)
                    if p:
                        meta["doubt_shots"].append(p)
                except Exception:
                    pass
            bad_reason = ""
            if meta.get("ocr_error"):
                bad_reason = f"OCR识别失败_{meta['ocr_error'][:30]}"
            elif page.get("problems"):
                bad_reason = "整页校验未通过_" + "_".join(page.get("problems") or [])[:40]
            if screens:
                for idx_s, (im, rows_s, err_s) in enumerate(screens):
                    if im is None:
                        continue
                    screen_bad = bool(err_s) or any(r.get("fallback") for r in rows_s)
                    if screen_bad and not bad_reason:
                        rs = [r for r in rows_s if r.get("fallback")]
                        bad_reason = "行存疑_" + (rs[0].get("batch") or rs[0].get("doc_no") or "未知") + "_" + \
                                    (",".join(rs[0].get("fallback_reasons") or [])[:40] or "识别存疑")
                    if keep_screens and callable(on_keep_shot):
                        try:
                            p2 = on_keep_shot(im, f"{self.LIST_NAME}_第{idx_s + 1}屏")
                            if p2:
                                meta["kept_shots"].append(p2)
                        except Exception:
                            pass
                # 存疑截图：有问题的屏；整页校验失败且没有具体问题行时保存全部屏（最多 3 屏）
                doubt_saved = 0
                for idx_s, (im, rows_s, err_s) in enumerate(screens):
                    if im is None:
                        continue
                    screen_bad = bool(err_s) or any(r.get("fallback") for r in rows_s)
                    need = screen_bad or (page.get("problems") and (not any(any(r.get("fallback") for r in s[1]) for s in screens)))
                    if need and doubt_saved < 3:
                        rr = next((r for r in rows_s if r.get("fallback")), None)
                        rs_reason = bad_reason
                        if rr:
                            rs_reason = f"行存疑_{(rr.get('batch') or rr.get('doc_no') or '未知')}_{','.join(rr.get('fallback_reasons') or [])[:30]}"
                        elif err_s:
                            rs_reason = f"OCR识别失败_{err_s[:40]}"
                        _save_doubt(im, f"{self.LIST_NAME}_第{idx_s + 1}屏_{rs_reason}")
                        doubt_saved += 1
        finally:
            # 内存销毁（不落盘的截图仅保留在局部变量，这里显式清空）
            try:
                for im, _r, _e in screens:
                    if im is not None:
                        try:
                            im.close()
                        except Exception:
                            pass
                screens.clear()
            except Exception:
                pass
        return res

    def _find_list_row_by_doc(self, doc_no, win=None, max_pages=30):
        """在列表里按单号定位行（必要时逐页翻找）；找到返回行 dict（含 detail_rect）。"""
        doc_no = str(doc_no or "").strip()
        if not doc_no:
            return None
        win = win or self._list_child_window()
        try:
            self._list_scroll_to_top(win)
        except Exception:
            pass
        for i in range(max_pages):
            rows = self._list_doc_rows()
            hit = next((r for r in rows if str(r.get("doc_no") or "").strip() == doc_no), None)
            if hit is not None:
                return hit
            if not self._list_scroll_page_down(win):
                break
        return None

    def find_list_row_by_batch(self, batch, win=None, max_pages=30, pieces=None, weight=None):
        """在列表 UIA 行里按批号定位行（仅用于回退时找到该行『详情』按钮/单号，不用于判定已录）。
        同批号可能有多行（如 Z13 14件/27件）：传了 pieces/weight 时优先返回件数重量完全一致的那一行。
        找不到返回 None。"""
        want = self._norm_batch(batch)
        if not want:
            return None
        win = win or self._list_child_window()
        try:
            self._list_scroll_to_top(win)
        except Exception:
            pass
        want_p = self._to_float(pieces) if pieces is not None else None
        want_w = self._to_float(weight) if weight is not None else None
        first = None
        for _ in range(max_pages):
            try:
                rows = self._list_doc_rows()
            except Exception:
                rows = []
            for r in rows:
                if self._norm_batch(r.get("batch")) != want:
                    continue
                if want_p is not None:
                    rp = self._to_float(r.get("pieces"))
                    rw = self._to_float(r.get("weight"))
                    w_ok = (want_w is None or rw is None
                            or abs(rw - want_w) <= max(0.05, abs(want_w) * 1e-4))
                    if rp is not None and abs(rp - want_p) < 0.01 and w_ok:
                        return r
                if first is None:
                    first = r
            if not self._list_scroll_page_down(win):
                break
        return first

    def read_existing_details(self, skip_navigate=False, only_docs=None):
        """只读遍历当前列表所有已有单据，回读明细行（不弃审、不保存）。
        返回 [{batch, grade, pieces, weight, doc_no, supplier}]，供清单比对标记已录/新增。
        skip_navigate=True：调用方刚导航并同步过业务日期，直接读当前页，避免再次切页把日期/焦点带偏。
        only_docs：只回读指定单号（列表截图OCR回退的问题行），其余行不点详情；
                   保留轮询等窗最长4秒、重试3次、漏单刷新补读一轮。"""
        if not skip_navigate:
            self.navigate_to(self.LIST_NAME)
            time.sleep(1.0)
        else:
            time.sleep(0.5)
        _child = self._find_mdi_child(self.LIST_NAME) or self._find_non_main_child(self.LIST_NAME)
        if _child is None:
            raise RuntimeError(f"找不到列表窗『{self.LIST_NAME}』，拒绝回读（避免读错页面）")
        # 目标页签在后台时点击详情会落到前台另一张列表上：必须真正切到最前并校验，切不过去就报错停止
        self._force_front(int(self.main.NativeWindowHandle), maximize=True)
        time.sleep(0.15)
        child_h = int(getattr(_child, "NativeWindowHandle", 0) or 0)
        if child_h != int(getattr(self.main, "NativeWindowHandle", 0) or 0):
            if not self._activate_mdi_child(_child):
                raise RuntimeError(f"目标列表页签『{self.LIST_NAME}』未能切到最前，拒绝回读/点击详情")
            time.sleep(0.15)
        time.sleep(0.4)
        only = None
        if only_docs is not None:
            only = [str(d).strip() for d in only_docs if str(d).strip()]
            if not only:
                return []
            log = self._ensure_log()
            log(f"[回退明细] 仅对列表OCR存疑/对不上的 {len(set(only))} 张单回读详情：{'、'.join(dict.fromkeys(only))}")
        rows = self._list_doc_rows()
        details = []
        seen = set()
        missing = []
        log = self._ensure_log()

        def _read_doc(r, doc_no, h):
            self.doc_hwnd = h
            n0 = len(details)
            for cols in self._detail_cells().values():
                b = cols.get("批号", {}).get("value")
                if not b or not str(b).strip():
                    continue
                details.append({
                    "batch": self._norm_batch(b),
                    "grade": str(cols.get("等级", {}).get("value") or "").strip(),
                    "pieces": self._to_float(cols.get("件数", {}).get("value")),
                    "weight": self._to_float(cols.get("重量", {}).get("value")),
                    "doc_no": doc_no,
                    "supplier": str(r.get("supplier") or ""),
                    "status": str(r.get("status") or "").strip(),
                    "via": "详情兜底",
                })
            if len(details) == n0:
                log(f"[回读] 单据 {doc_no} 单据窗已打开但未读到明细行")
            self.close_doc()
            time.sleep(0.4)

        # 指定单号可能在其他滚动屏：按单号逐页查找，不整批回读
        todo_rows = []
        if only is not None:
            try:
                self._list_scroll_to_top(_child)
            except Exception:
                pass
            found = {str(r.get("doc_no") or "").strip(): r for r in rows if str(r.get("doc_no") or "").strip()}
            for doc_no in dict.fromkeys(only):
                r = found.get(doc_no)
                if r is None:
                    r = self._find_list_row_by_doc(doc_no, win=_child)
                    if r is not None:
                        found[doc_no] = r
                if r is not None and r.get("detail_rect") is not None:
                    todo_rows.append(r)
                else:
                    log(f"[回读] 列表找不到单据 {doc_no} 的行/详情按钮，稍后刷新再找")
                    missing.append(doc_no)
        else:
            todo_rows = rows

        for r in todo_rows:
            doc_no = str(r.get("doc_no") or "").strip()
            if not doc_no or doc_no in seen:
                continue
            seen.add(doc_no)
            if r.get("detail_rect") is None:
                log(f"[回读] 单据 {doc_no} 取不到『详情』按钮位置，跳过")
                missing.append(doc_no)
                continue
            h = self._open_doc_from_list_row(r, attempts=3, wait_each=4.0, log=log)
            if not h:
                log(f"[回读] 单据 {doc_no} 重试 3 次后仍未打开单据窗，稍后第二轮补读")
                missing.append(doc_no)
                continue
            _read_doc(r, doc_no, h)
        # 第二轮补读：把第一轮没打开单据窗的单据补回来（刷新列表后按单号定位再点详情）
        if missing:
            log(f"[回读] 第一轮漏读 {len(missing)} 张单（{'、'.join(missing)}），刷新列表后补读…")
            try:
                ckq = getattr(self, "_click_list_query", None)
                if callable(ckq):
                    ckq(self.LIST_NAME, wait=1.5)
                else:
                    time.sleep(1.5)
            except Exception:
                time.sleep(1.5)
            try:
                self._list_scroll_to_top(_child)
            except Exception:
                pass
            try:
                rows2 = self._list_doc_rows()
            except Exception:
                rows2 = []
            for doc_no in missing:
                r2 = next((x for x in rows2 if str(x.get("doc_no") or "").strip() == doc_no), None)
                if r2 is None:
                    try:
                        r2 = self._find_list_row_by_doc(doc_no, win=_child)
                    except Exception:
                        r2 = None
                if r2 is None or r2.get("detail_rect") is None:
                    log(f"[回读] 补读找不到行/详情按钮：{doc_no}")
                    continue
                h = self._open_doc_from_list_row(r2, attempts=2, wait_each=4.0, log=log)
                if not h:
                    log(f"[回读] 补读仍失败：{doc_no}")
                    continue
                _read_doc(r2, doc_no, h)
            got_docs = {str(d.get("doc_no") or "").strip() for d in details}
            still = [d for d in missing if d not in got_docs]
            if still:
                log(f"[回读] 第二轮后仍漏读：{'、'.join(still)}")
            else:
                log(f"[回读] 第二轮补读完成，漏读单据已全部读回（共 {len(details)} 行明细）")
        return details


# ==================== 采购入库（原料入库单） ====================
class PocInboundClient(PocClient):
    """采购入库写单。

    与出库单的实测差异：
    - 列表『原料采购入库列表』点【新增】直接开『原料入库』单据窗；
    - 基础信息：仓库固定、入库类型=采购入库、**供应商每单必选**、操作人默认空；
    - 明细：点【新增】弹『查询』窗 → 窗内列表搜索框按批号搜 → 勾该行『选择』格 → 【确认】带回
      （该弹窗没有数量列，出库那套"双击数量格带回"不适用）；
    - 带回后明细行件数需手填，重量按 单箱重×件数 自动算出。
    """

    LIST_NAME = "原料采购入库列表"
    DOC_TITLE = "原料入库"
    DLG_TITLE = "查询"

    def __init__(self, cfg: dict, anchors: dict, full_cfg: dict = None):
        super().__init__(cfg, anchors, full_cfg)
        self.doc_anc = dict(anchors.get("in_doc", {}) or {})
        # 采购入库单工具栏坐标兜底：配置里在 purchase_doc.toolbar，补进 doc_anc 的 toolbar_* 键
        _tb = (anchors.get("purchase_doc", {}) or {}).get("toolbar") or {}
        for _k in ("save", "delete", "approve", "unapprove", "preview", "print"):
            if _tb.get(_k) is not None and f"toolbar_{_k}" not in self.doc_anc:
                self.doc_anc[f"toolbar_{_k}"] = tuple(_tb.get(_k))
        self.vendor_ok = False

    def validate_outbound_header(self, win=None):
        """采购/调拨入库单表头校验：入库单没有领用部门/领用人/出库类型，
        不能套用出库单的 OUT_META_FIELDS 必填项；只校验单据上真实存在的公共字段，
        供应商/入库员/存货名称等由 runner 的 audit_doc 在保存前强制校验。"""
        win = win or self._doc_win()
        missing, values = [], {}
        for aid, label in (("tWare", "仓库"), ("tUser", "操作人")):
            ctrl = self._doc_ctrl(win, aid)
            if ctrl is None:
                continue
            val = self._ctrl_value(ctrl).strip()
            values[label] = val
            if not val:
                missing.append(label)
        return missing, values

    # ---- 找窗（先顶层枚举，再退回主窗子窗） ----
    def _wait_win(self, title: str, timeout: float = 4.0):
        end = time.time() + timeout
        while time.time() < end:
            try:
                h = find_window_by_title(title)
            except Exception:
                h = None
            if not h:
                try:
                    w = self.main.WindowControl(searchDepth=6, Name=title)
                    if w.Exists(0.2) and w.NativeWindowHandle:
                        h = w.NativeWindowHandle
                except Exception:
                    h = None
            if h:
                return h
            time.sleep(0.25)
        return None

    def _close_win(self, hwnd):
        try:
            ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)
        except Exception:
            pass
        time.sleep(0.4)

    # ---- 开一张新的入库单 ----
    def open_new_inbound(self, supplier: str):
        import pyautogui

        # 只清残留单据窗/弹窗，保留已有列表页签（不关闭列表工作区）
        self._close_doc_windows()
        self._force_front(self.main.NativeWindowHandle, maximize=True)
        time.sleep(0.4)

        self.ensure_list_page(self.LIST_NAME, timeout=self.LIST_PAGE_READY_TIMEOUT,
                              retries=self.LIST_PAGE_READY_RETRIES, allow_reuse=True,
                              log=self._ensure_log(), raise_on_fail=True)
        child = self._find_mdi_child(self.LIST_NAME) or self._find_non_main_child(self.LIST_NAME)
        if child is None:
            raise ListPageNotReadyError(f"POC 主窗口未就绪：入库列表页未就绪",
                                        info={"list_name": self.LIST_NAME, "ok": False, "reason": "主窗口未找到"})
        if not self._activate_mdi_child(child):
            raise RuntimeError(f"目标列表页签『{self.LIST_NAME}』未能切到最前，无法新增单据")
        time.sleep(0.4)

        self.doc_hwnd = None
        for _ in range(2):
            self._click_btn_in(self._find_mdi_child(self.LIST_NAME) or child, "新增")
            time.sleep(0.35)
            self.doc_hwnd = self._wait_win(self.DOC_TITLE, 4.0)
            if self.doc_hwnd:
                break
            self._force_front(self.main.NativeWindowHandle, maximize=True)
            time.sleep(0.4)
        if not self.doc_hwnd:
            raise RuntimeError("点【新增】后没弹出『原料入库』单据窗")
        self._force_front(self.doc_hwnd, maximize=False)
        time.sleep(0.4)
        pyautogui.click(960, 540)  # 点一下单据空白处，让焦点落在单据上
        time.sleep(0.2)

        self.fill_inbound_base(supplier)
        self._shot("in_doc_open")
        return bool(getattr(self, "vendor_ok", False))

    def fill_inbound_base(self, supplier: str):
        fixed = (self.full_cfg or {}).get("fixed_inbound", {})
        operator = fixed.get("operator", "丁迎港")
        if operator:
            ok = False
            for _ in range(2):
                self._set_ref_field("operator", operator)
                if self._read_ref_field("operator"):
                    ok = True
                    break
                time.sleep(0.3)
            if not ok:
                self.warnings.append(f"「操作人」没选上（配置值：{operator}），请手工补")
        if supplier:
            ok = False
            for _ in range(2):
                self._set_ref_field("vendor", supplier)
                if self._read_ref_field("vendor"):
                    ok = True
                    break
                time.sleep(0.3)
            self.vendor_ok = ok
            if not ok:
                self.warnings.append(f"「供应商」没选上（{supplier}），请手工补")
            else:
                print(f"    [基础信息] 供应商 = {supplier}")
        self._clear_remark()

    # ---- 在查询弹窗里挑行：批号+等级相同，必要时按规格+等级唯一定位 ----
    def _pick_inbound_row(self, rows: list, item: dict):
        def _norm(v):
            return re.sub(r"\s+", "", str(v or "")).upper()

        want_batch = _norm(item.get("batch_no"))
        want_grade = _norm(item.get("grade"))
        want_spec = _norm(item.get("spec"))
        want_brand = _norm(item.get("brand"))

        def _get(row, *keys):
            for col, cell in row.items():
                c = (col or "").strip()
                if any(k in c for k in keys):
                    return cell
            return None

        exact, loose = [], []
        for row in rows:
            b = _get(row, "批次", "批号")
            g = _get(row, "等级")
            s = _get(row, "规格")
            br = _get(row, "品牌")
            if b is None or g is None:
                continue
            if want_batch and _norm(b.get("value")) == want_batch:
                if not want_grade or _norm(g.get("value")) == want_grade:
                    exact.append(row)
                continue
            if (not want_grade or _norm(g.get("value")) == want_grade) and \
               (not want_spec or _norm(s.get("value") if s else "") == want_spec) and \
               (not want_brand or _norm(br.get("value") if br else "") == want_brand):
                loose.append(row)

        if len(exact) == 1:
            return exact[0], None
        if len(exact) > 1:
            return exact[0], f"批号 {item.get('batch_no')}（等级 {item.get('grade')}）命中多行，取了第一行，请复核"
        if len(loose) == 1:
            bv = _get(loose[0], "批次", "批号")
            return loose[0], (f"清单批号 {item.get('batch_no')} 在 POC 存货里没有，已按「等级+规格+品牌」"
                              f"唯一定位到批次 {bv.get('value') if bv else '?'}，请复核")
        return None, None

    # ---- 录一条明细 ----
    def enter_one_inbound(self, item: dict, line_no: int):
        import pyautogui

        self._ensure_main_maximized()
        self._force_front(self.doc_hwnd, maximize=False)
        time.sleep(0.2)

        dlg_hwnd = None
        for _ in range(2):
            self._click_btn_in(self._doc_win(), "新增")
            self._t_wait("in_dlg_open", lambda: self._wait_win(self.DLG_TITLE, 0.5) is not None, timeout=3.5)
            dlg_hwnd = self._wait_win(self.DLG_TITLE, 0.5)
            if dlg_hwnd:
                break
            self._force_front(self.doc_hwnd, maximize=False)
            time.sleep(0.4)
        if not dlg_hwnd:
            raise RuntimeError(f"第{line_no}条：点明细【新增】没弹出存货『查询』窗")
        dlg = self.ua.ControlFromHandle(dlg_hwnd)
        self._force_front(dlg_hwnd, maximize=False)
        try:
            dlg.SetActive()
        except Exception:
            pass
        time.sleep(0.3)

        # 弹窗内嵌列表的搜索框按批号过滤（搜索框位置保留原锚点，搜索按钮先截屏识别「搜索」再点击）
        bx, by = self.anc["in_dlg_search_box"]
        pyautogui.click(bx, by)
        time.sleep(0.3)
        pyautogui.hotkey("ctrl", "a")
        time.sleep(0.1)
        self._set_clipboard(str(item.get("batch_no") or ""))
        pyautogui.hotkey("ctrl", "v")
        time.sleep(0.3)
        sx, sy = self.anc["in_dlg_search_btn"]
        self._vision_click(["搜索", "查询"], anchor=(sx, sy), hwnd=dlg_hwnd,
                           label="入库搜索按钮", retries=0, prefer="bottom", settle=False)
        def _rows_ready():
            try:
                return len(self._popup_rows(dlg)) > 0
            except Exception:
                return False
        self._t_wait("in_search", _rows_ready, timeout=1.5)
        self._shot(f"in_search_{item.get('batch_no')}")

        rows = []
        try:
            rows = self._popup_rows(dlg)
        except Exception:
            rows = []
        target, note = self._pick_inbound_row(rows, item)
        if target is None:
            self.warnings.append(
                f"批次 {item.get('batch_no')}（等级 {item.get('grade')}）在 POC 存货里没找到相符行，"
                f"本条未录入，请手工补")
            self._close_win(dlg_hwnd)
            return
        if note:
            self.warnings.append(note)

        # 勾『选择』格
        sel = None
        for col, cell in target.items():
            if "选择" in (col or ""):
                sel = cell
                break
        if sel is not None and sel.get("rect") is not None:
            r = sel["rect"]
            pyautogui.click((r[0] + r[2]) // 2, (r[1] + r[3]) // 2)
        else:
            first = next(iter(target.values()))
            r = first["rect"]
            pyautogui.click((r[0] + r[2]) // 2 - 250, (r[1] + r[3]) // 2)
        self._t_sleep("in_check")

        # 确认带回：UIA 取按钮矩形后物理点击（DevExpress 自绘按钮 UIA.Click 常不响应）
        confirm = self._popup_btn(dlg, "确认", self.anc["in_dlg_confirm_btn"])
        if confirm:
            pyautogui.click(*confirm)

        # 定位刚带回的行（按 POC 批次）
        got_batch = None
        for col, cell in target.items():
            if "批次" in (col or "") or "批号" in (col or ""):
                got_batch = cell.get("value")
                break
        got_batch = got_batch or item.get("batch_no")

        self._force_front(self.doc_hwnd, maximize=False)
        def _row_ready():
            try:
                return self._find_batch_row_rect(got_batch) is not None
            except Exception:
                return False
        self._t_wait("in_confirm", _row_ready, timeout=2.5)
        rect = self._find_batch_row_rect(got_batch)
        if rect is None:
            self.warnings.append(f"批次 {got_batch} 已勾选带回但没在明细里定位到行，请手工检查件数")
            return

        # 填件数（重量自动 = 单箱重×件数）
        pieces = self._to_float(item.get("pieces"))
        qty_str = str(int(pieces)) if abs(pieces - int(pieces)) < 1e-6 else f"{pieces:.2f}"
        qx = self.anc["in_qty_col_x"]
        qy = (rect.top + rect.bottom) // 2
        self._fill_qty(qx, qy, qty_str)

        # 回读重量做校验；未带出（0/空）或偏差过大时按清单补填重量
        want_w = self._to_float(item.get("weight"))
        got_w = self._read_in_weight(got_batch)
        need_fill = False
        if want_w and want_w > 0:
            if got_w is None or abs(got_w) < 1e-9:
                need_fill = True  # 重量没自动带出
            elif abs(got_w - want_w) / want_w > 0.02:
                need_fill = True  # 偏差超过 2%，按清单覆盖
        if need_fill:
            wstr = f"{want_w:.2f}".rstrip("0").rstrip(".")
            self._fill_qty(self.anc["in_weight_col_x"], qy, wstr)
            time.sleep(0.2)
            after_w = self._read_in_weight(got_batch)
            if after_w is not None and want_w > 0 and abs(after_w - want_w) / want_w <= 0.02:
                print(f"    [补填重量] {got_batch} 重量 {after_w:.2f} ← 清单 {want_w:.2f} OK")
            else:
                self.warnings.append(
                    f"批次 {got_batch}：重量补填后仍 {after_w}，清单 {want_w:.2f}，请复核")
        elif got_w is not None and want_w > 0:
            diff = abs(got_w - want_w) / want_w
            if diff > 0.02:
                self.warnings.append(
                    f"批次 {got_batch}：单据重量 {got_w:.2f} 与清单 {want_w:.2f} 差 {diff*100:.1f}%"
                    f"（件数 {qty_str}，单箱重可能不一致），请复核")
            else:
                print(f"    [校验] {got_batch} 件数 {qty_str} 重量 {got_w:.2f} ≈ 清单 {want_w:.2f} OK")

        # 选货位（采购/调拨统一）：货位缺省华茂原料仓库-玻璃厂
        slot = ((self.full_cfg or {}).get("fixed_outbound", {}).get("slot")
                or (self.full_cfg or {}).get("inbound_warehouse")
                or "华茂原料仓库-玻璃厂")
        if slot:
            self._fill_slot(item.get("batch_no"), slot)
        self._shot(f"in_line_{line_no}")

    # ==================== 反向清理：报表已删、POC 里还留着的批号 ====================
    def find_doc_rows_by_batch(self, batch: str) -> list:
        """在列表里按批号找单据行（返回 [{row, doc_no, batch, pieces, weight, status, detail_rect}]）。"""
        nb = self._norm(batch)
        out = []
        for r in self._list_doc_rows():
            if nb and nb == self._norm(r.get("batch")):
                out.append(r)
        return out

    def _click_detail_delete(self):
        """点明细区『删除』按钮（限定 Y>280，避开顶部工具栏同名按钮）。"""
        import pyautogui
        doc = self._doc_win()
        found = []

        def walk(x, d=0):
            if d > 12:
                return
            try:
                if x.ControlTypeName == "ButtonControl" and (x.Name or "").strip() == "删除":
                    r = x.BoundingRectangle
                    if r.top > 280 and r.right > r.left:
                        found.append(r)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(doc)
        if found:
            r = found[0]
            pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
            time.sleep(0.4)
            return True
        xy = (self.doc_anc or {}).get("detail_delete")
        if xy:
            # 截屏识别明细区【删除】按钮（近锚点优先，避开顶部工具栏同名按钮），识别不到回退锚点
            self._vision_click(["删除"], anchor=xy, hwnd=getattr(doc, "NativeWindowHandle", None),
                               label="明细删除按钮", retries=0, prefer="bottom", settle=False)
            time.sleep(0.4)
            return True
        return False

    def remove_batch_from_doc(self, batch: str, grade: str = "", approve_after: bool = True) -> dict:
        """把含指定批号的明细行从单据里删掉：弃审 → 选中该行 → 明细删除 → 保存 → 审核。

        只删这一行明细；单据里还有别的明细时保留单据。返回
        {"ok": bool, "doc_no": str, "msg": str}。
        """
        import pyautogui
        nb = self._norm(batch)
        rows = self.find_doc_rows_by_batch(batch)
        if not rows:
            return {"ok": False, "doc_no": "", "msg": "列表里没有含此批号的单据"}
        r = rows[0]
        doc_no = str(r.get("doc_no") or "")
        rect = r.get("detail_rect")
        if rect is None:
            return {"ok": False, "doc_no": doc_no, "msg": "列表行没有『详情』格，打不开单据"}
        pyautogui.click((rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2)
        time.sleep(1.5)
        h = self._find_child_hwnd(self.DOC_TITLE)
        if not h:
            return {"ok": False, "doc_no": doc_no, "msg": f"没打开单据窗『{self.DOC_TITLE}』"}
        self.doc_hwnd = h
        self._force_front(h, maximize=False)
        time.sleep(0.3)

        status = str(r.get("status") or "")
        was_approved = "审核" in status and "未审" not in status and "弃审" not in status
        if was_approved:
            self._click_toolbar_button("弃审", "toolbar_unapprove")
            time.sleep(0.6)

        # 选中目标明细行：点该行批号格
        target_rect = None
        for cols in self._detail_cells().values():
            bv = cols.get("批号")
            if bv is None:
                continue
            if nb != self._norm(bv["value"]):
                continue
            gv = cols.get("等级", {}).get("value")
            if grade and gv and not self._grade_eq(grade, gv):
                continue
            target_rect = bv["rect"]
            break
        if target_rect is None:
            self.close_doc()
            return {"ok": False, "doc_no": doc_no, "msg": "单据里没定位到该批号明细行"}
        pyautogui.click((target_rect.left + target_rect.right) // 2,
                        (target_rect.top + target_rect.bottom) // 2)
        time.sleep(0.3)
        if not self._click_detail_delete():
            self.close_doc()
            return {"ok": False, "doc_no": doc_no, "msg": "没找到明细区『删除』按钮"}
        time.sleep(0.6)

        # 删后回读：批号应已消失
        still = any(nb == self._norm(c.get("批号", {}).get("value") or "")
                    for c in self._detail_cells().values())
        if still:
            self.close_doc()
            return {"ok": False, "doc_no": doc_no, "msg": "点删除后明细行仍在，可能未生效"}

        self._click_toolbar_button("保存", "toolbar_save")
        time.sleep(1.2)
        if approve_after:
            self._click_toolbar_button("审核", "toolbar_approve")
            time.sleep(0.8)
        self.close_doc()
        return {"ok": True, "doc_no": doc_no,
                "msg": f"已删明细并{'重新审核' if approve_after else '保存草稿'}"}

    def update_detail_qty(self, doc_no: str, batch: str, grade: str = "",
                          pieces=0, weight=0, approve_after: bool = True,
                          expect_pieces=None, expect_weight=None) -> dict:
        """同批号后续追加数量：打开原单 → 校验旧明细 → 弃审 → 改件数/重量 → 保存 → 审核。

        只允许把同一条明细的件数/重量改大或按预期旧值修改；修改前后都回读校验，
        任一环节不符就不保存/不审核，避免改错单据或把未审核单落在中间状态。
        """
        nb = self._norm(batch)
        want_p = self._to_float(pieces)
        want_w = self._to_float(weight)
        exp_p = None if expect_pieces in (None, "") else self._to_float(expect_pieces)
        exp_w = None if expect_weight in (None, "") else self._to_float(expect_weight)
        if not doc_no or not nb or want_p is None or want_w is None:
            return {"ok": False, "doc_no": doc_no, "msg": "缺少单号/批号/新件数重量，未修改"}
        if exp_p is not None and want_p < exp_p - 1e-6:
            return {"ok": False, "doc_no": doc_no, "msg": "新件数小于原单件数，非追加数量，不自动修改"}
        target = None
        try:
            target = self.open_existing_doc(doc_no, unapprove=False)
        except Exception as e:
            return {"ok": False, "doc_no": doc_no, "msg": f"打开原单失败：{type(e).__name__}: {e}"}
        doc_no = str(target.get("doc_no") or doc_no)
        st = str(target.get("status") or "").strip()
        was_approved = (any(w in st for w in ("审核通过", "已审核", "已审"))
                        and not any(w in st for w in ("待审核", "未审核", "未审", "弃审")))

        def _find_target_row():
            matches = []
            for rn, cols in (self._detail_cells() or {}).items():
                bv = cols.get("批号") or cols.get("批次")
                if bv is None or self._norm(bv.get("value")) != nb:
                    continue
                gv = str((cols.get("等级") or {}).get("value") or "").strip()
                if grade and gv and not self._grade_eq(grade, gv):
                    continue
                matches.append((rn, cols))
            return matches

        matches = _find_target_row()
        if len(matches) != 1:
            self.discard_doc()
            return {"ok": False, "doc_no": doc_no,
                    "msg": f"单据里匹配批号 {batch} 的明细行数为 {len(matches)}，不自动修改"}
        rn, cols = matches[0]
        cur_p = self._to_float((cols.get("件数") or {}).get("value"))
        cur_w = self._to_float((cols.get("重量") or {}).get("value"))
        if exp_p is not None and (cur_p is None or abs(cur_p - exp_p) > 0.01):
            self.discard_doc()
            return {"ok": False, "doc_no": doc_no,
                    "msg": f"原单当前 {cur_p} 件与预期 {exp_p} 件不一致，不自动修改"}
        if exp_w is not None and (cur_w is None or abs(cur_w - exp_w) > 0.05):
            self.discard_doc()
            return {"ok": False, "doc_no": doc_no,
                    "msg": f"原单当前 {cur_w} kg与预期 {exp_w} kg不一致，不自动修改"}

        try:
            if was_approved:
                self.unapprove()
                time.sleep(0.5)
            ok_adj = self._adjust_row(cols, {
                "batch_no": batch, "grade": grade,
                "pieces": want_p, "weight": want_w,
            })
            matches2 = _find_target_row()
            if not matches2:
                raise RuntimeError("改后未找到原批号明细行")
            cols2 = matches2[0][1]
            read_p = self._to_float((cols2.get("件数") or {}).get("value"))
            read_w = self._to_float((cols2.get("重量") or {}).get("value"))
            if (not ok_adj or read_p is None or abs(read_p - want_p) > 0.01
                    or read_w is None or abs(read_w - want_w) > 0.05):
                raise RuntimeError(f"改后回读不符：件数 {read_p}（期望 {want_p}），重量 {read_w}（期望 {want_w}）")
            self._click_toolbar_button("保存", "toolbar_save")
            time.sleep(1.2)
            if approve_after:
                self._click_toolbar_button("审核", "toolbar_approve")
                time.sleep(0.8)
            self.close_doc()
            # 回到列表后点一次【查询】，让列表底部合计刷新为新件数/重量（避免 OCR 交叉校验读到旧合计）
            try:
                time.sleep(0.3)
                self._click_list_query(self.LIST_NAME, wait=1.2)
            except Exception:
                pass
            return {"ok": True, "doc_no": doc_no,
                    "old_pieces": cur_p, "old_weight": cur_w,
                    "new_pieces": want_p, "new_weight": want_w,
                    "was_approved": was_approved, "approved": bool(approve_after),
                    "msg": f"{cur_p:g}件/{cur_w:g}kg → {want_p:g}件/{want_w:g}kg 已保存"
                           f"{'并重新审核' if approve_after else '（草稿）'}"}
        except Exception as e:
            # 已经动过明细：尝试保存并按原审核状态恢复，避免把单据留在未审核半成品
            try:
                self._click_toolbar_button("保存", "toolbar_save")
                time.sleep(0.8)
                if was_approved or approve_after:
                    self._click_toolbar_button("审核", "toolbar_approve")
                    time.sleep(0.6)
            except Exception:
                pass
            try:
                self.close_doc()
            except Exception:
                pass
            return {"ok": False, "doc_no": doc_no,
                    "msg": f"修改明细失败：{type(e).__name__}: {e}"}

    # ==================== 存货明细档案：自动新建（入库缺批号时） ====================
    ITEM_DLG_TITLE = "明细保存"

    def _item_dlg(self, retries: int = 3):
        """返回当前可见的『明细保存』窗（uiautomation WindowControl），没有返回 None。"""
        if self.ua is None:
            self.attach()
        for _ in range(retries):
            h = find_window_by_title(self.ITEM_DLG_TITLE)
            if h:
                return self.ua.ControlFromHandle(h)
            time.sleep(0.8)
        return None

    def _pin(self, hwnd, on: bool = True):
        """按用户要求，POC 不再固定置顶；这里只负责把已被钉住的窗口解除 topmost。
        WPS、豆包等窗口随时可再盖到前面，脚本点击前会用 BringWindowToTop 临时提前台。"""
        if not hwnd:
            return
        try:
            import win32con
            import win32gui
            win32gui.SetWindowPos(
                hwnd, win32con.HWND_NOTOPMOST,
                0, 0, 0, 0, win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_SHOWWINDOW)
            time.sleep(0.4)
        except Exception:
            pass

    def _item_nav_dark(self) -> float:
        """左侧『存货配置选项』菜单的深色像素比例：>0.03 说明配置页在前台可见。
        自绘控件无法用 UIA 判断遮挡（IsOffscreen 恒为 False），只能看像素。"""
        try:
            from PIL import ImageGrab
            import win32gui
            r = win32gui.GetWindowRect(self.main.NativeWindowHandle)
            box = (r[0] + 20, r[1] + 180, r[0] + 150, r[1] + 270)
            im = ImageGrab.grab().crop(box).convert("L")
            d = list(im.getdata())
            return sum(1 for v in d if v < 120) / max(1, len(d))
        except Exception:
            return 0.0

    def _item_config_ready(self) -> bool:
        """是否已在『存货明细配置』页：该页的『添加』按钮在左侧工具栏（x<500, y<400）；
        『存货档案配置』页的同名按钮在 x≈756，据此区分两个页。"""
        add = self.main.ButtonControl(searchDepth=12, Name="添加")
        if not add.Exists(1):
            return False
        try:
            r = add.BoundingRectangle
        except Exception:
            return False
        return r.left < 500 and r.top < 400

    def _item_detail_ready(self) -> bool:
        """是否已在『存货明细配置』子页（不是规格配置/存货档案配置）。"""
        try:
            if not self._item_config_ready():
                return False
            # 『设置品牌排序』按钮 + 『存货明细配置』列表必须同时出现，才认定真正进入明细配置页
            has_btn = self.main.ButtonControl(searchDepth=12, Name="设置品牌排序").Exists(0.2)
            has_list = self.main.ListControl(searchDepth=12, Name="存货明细配置").Exists(0.2)
            return bool(has_btn and has_list)
        except Exception:
            return False

    def _hide_docs_for_config(self):
        """自动建档前临时隐藏已打开的单据窗：POC 单据窗最大化时会盖住主窗 Ribbon，
        导致点击『存货基础资料配置』实际落到单据上。隐藏只是窗口层面，不关闭、不丢已录明细。"""
        hidden = list(getattr(self, "_hidden_docs_for_config", []) or [])
        user32 = ctypes.windll.user32
        cands = []
        h = int(getattr(self, "doc_hwnd", 0) or 0)
        if h and user32.IsWindow(h):
            cands.append(h)
        try:
            doc_title = str(getattr(self, "DOC_TITLE", "原料入库") or "")
            for _ctrl, hw, nm in self._all_non_main_children():
                if hw and nm and nm == doc_title and hw not in cands:
                    cands.append(int(hw))
        except Exception:
            pass
        for hw in cands:
            try:
                if user32.IsWindow(hw) and user32.IsWindowVisible(hw) and hw not in hidden:
                    user32.ShowWindow(hw, 0)   # SW_HIDE
                    time.sleep(0.35)
                    hidden.append(hw)
            except Exception:
                pass
        self._hidden_docs_for_config = hidden
        return hidden

    def _restore_docs_after_config(self, close_config: bool = False, log=None):
        """自动建档结束：关闭配置子窗（可选）→ 恢复并激活之前隐藏的单据窗。"""
        log = log or (lambda *_a, **_k: None)
        if close_config:
            try:
                self._close_mdi_child("存货基础资料配置")
                time.sleep(0.5)
            except Exception:
                pass
        hidden = list(getattr(self, "_hidden_docs_for_config", []) or [])
        self._hidden_docs_for_config = []
        user32 = ctypes.windll.user32
        for hw in hidden:
            try:
                if not user32.IsWindow(hw):
                    continue
                user32.ShowWindow(hw, 5)       # SW_SHOW
                time.sleep(0.35)
                if user32.IsIconic(hw):
                    user32.ShowWindow(hw, 9)   # SW_RESTORE
                user32.ShowWindow(hw, 3)       # SW_MAXIMIZE（同时激活 MDI 子窗）
                time.sleep(0.35)
                if int(getattr(self, "doc_hwnd", 0) or 0) == 0:
                    self.doc_hwnd = hw
                log(f"[自动建档] 已恢复单据窗（hwnd={hw}）")
            except Exception:
                pass
        return bool(hidden)

    def _open_item_config_page(self, target_page: str = "存货明细配置") -> bool:
        """打开『存货基础资料配置』并按需切到 target_page（默认『存货明细配置』）；返回是否到达。

        POC 的『存货基础资料配置』是 MDI 子窗：先点 Ribbon『存货档案管理』→
        『存货基础资料配置』打开它（默认停规格配置页），再点左侧菜单切页。
        target_page=None 时只打开窗口、不点左侧菜单（自动建档需要按
        规格配置→存货档案配置→存货明细配置 的顺序逐页校验）。"""
        import pyautogui
        main_h = self.main.NativeWindowHandle
        # 若单据窗开着且最大化，会遮住 Ribbon：先临时隐藏（不关闭、不丢明细），建完档再恢复
        try:
            self._hide_docs_for_config()
        except Exception:
            pass
        self._force_front(main_h, maximize=True)
        time.sleep(0.5)
        pyautogui.press("esc")
        time.sleep(0.4)
        for _ in range(2):
            if target_page is None:
                cfg_child = self._find_non_main_child("存货基础资料配置")
                if cfg_child is not None:
                    if target_page is None:
                        # 配置窗可能被列表/单据页签盖住：先切回配置页签，否则下面点左侧菜单会落空
                        self._activate_mdi_child(cfg_child)
                        time.sleep(0.4)
                    return True
            if target_page is not None and self._item_detail_ready():
                break
            # 1) 基础资料配置子窗没开时，点 Ribbon『存货基础资料配置』按钮打开它
            menu = self.main.ListItemControl(searchDepth=12, Name=target_page or "规格配置")
            if not menu.Exists(0.4):
                tab = self.main.TabItemControl(searchDepth=10, Name="存货档案管理")
                if tab.Exists(1.0):
                    self._select_ribbon_tab("存货档案管理")
                    time.sleep(0.3)
                # 优先用 UIA：Ribbon『存货档案管理 → 存货配置』工具栏里的按钮（不依赖 OCR/固定坐标）
                clicked = False
                try:
                    tb = self.main.ToolBarControl(searchDepth=12, Name="存货配置")
                    if tb.Exists(0.5):
                        for ch in tb.GetChildren():
                            if ch.ControlTypeName == "ButtonControl":
                                r = ch.BoundingRectangle
                                pyautogui.click(r.xcenter(), r.ycenter())
                                clicked = True
                                break
                except Exception:
                    clicked = False
                if not clicked:
                    # 回退：只认完整按钮名『存货基础资料配置』（不能只用『存货配置』，会命中下方分组标题）
                    self._vision_click(["存货基础资料配置"], anchor=self.anc.get("item_open_btn", (56, 87)),
                                       hwnd=main_h, label="存货基础资料配置按钮", retries=0, settle=False)
                time.sleep(1.8)
                menu = self.main.ListItemControl(searchDepth=12, Name=target_page or "规格配置")
            if target_page is None:
                if self._find_non_main_child("存货基础资料配置") is not None:
                    return True
                continue
            # 2) 左菜单点目标页
            if menu.Exists(0.8):
                r = menu.BoundingRectangle
                pyautogui.click(r.xcenter(), r.ycenter())
                time.sleep(1.5)
            self._force_front(main_h, maximize=True)
        if target_page is None:
            cfg_child = self._find_non_main_child("存货基础资料配置")
            if cfg_child is not None:
                self._activate_mdi_child(cfg_child)
                time.sleep(0.4)
                return True
            return False
        return self._item_detail_ready()

    # 存货明细窗（667×444）内各字段中心坐标，相对窗口左上角；实测值
    ITEM_DLG_FIELDS = {
        "tNO": (200, 52), "tBookS": (200, 83), "tBatch": (180, 112), "tGrade": (515, 112),
        "tPrintName": (180, 143), "tPrintStd": (515, 143), "tCBrand": (515, 172),
        "tTwins": (180, 172), "tUnitM": (180, 232), "tUnitS": (515, 232),
        "tProportion": (180, 262), "tProportionSub": (515, 262), "tRemark": (180, 322),
    }

    def _item_ctl(self, dlg, key: str):
        """按坐标取明细窗里的控件（AutomationId 在多页重复，只有坐标唯一）。"""
        if self.ua is None:
            return None
        dx, dy = self.ITEM_DLG_FIELDS[key]
        import win32gui
        r = win32gui.GetWindowRect(dlg.NativeWindowHandle)
        c = self.ua.ControlFromPoint(r[0] + dx, r[1] + dy)
        for _ in range(4):
            if c is None:
                return None
            try:
                c.GetValuePattern()
                return c
            except Exception:
                try:
                    c = c.GetParentControl()
                except Exception:
                    return None
        return c

    def _item_read(self, dlg, key: str) -> str:
        c = self._item_ctl(dlg, key)
        if c is None:
            return ""
        try:
            v = c.GetValuePattern().Value
            if v is not None:
                return str(v)
        except Exception:
            pass
        try:
            return str(c.GetTextPattern().DocumentRange.GetText(-1) or "")
        except Exception:
            return str(c.Name or "")

    def _item_set_text(self, dlg, key: str, value) -> bool:
        """填文本：UIA SetValue → Legacy SetValue → 点击+键入 → WM_SETTEXT，逐级回读确认。"""
        import pyautogui
        import win32con
        import win32gui
        c = self._item_ctl(dlg, key)
        if c is None:
            return False
        target = "" if value is None else str(value)
        try:
            c.GetValuePattern().SetValue(target)
            time.sleep(0.2)
            if self._item_read(dlg, key).strip() == target.strip():
                return True
        except Exception:
            pass
        try:
            c.GetLegacyIAccessiblePattern().SetValue(target)
            time.sleep(0.25)
            if self._item_read(dlg, key).strip() == target.strip():
                return True
        except Exception:
            pass
        # 键盘：先聚焦再输入（不点下拉箭头，避免展开列表）
        try:
            r = c.BoundingRectangle
            self._force_front(dlg.NativeWindowHandle, maximize=False, pin=True)
            c.SetFocus()
            time.sleep(0.25)
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.1)
            pyautogui.typewrite(target, interval=0.03)
            time.sleep(0.35)
            if self._item_read(dlg, key).strip() == target.strip():
                return True
        except Exception:
            pass
        # 底层：WM_SETTEXT 给该点最深的子控件
        try:
            o = win32gui.ClientToScreen(dlg.NativeWindowHandle, (0, 0))
            r = c.BoundingRectangle
            px, py = (r.left + r.right) // 2 - o[0], (r.top + r.bottom) // 2 - o[1]
            h = dlg.NativeWindowHandle
            while True:
                ch = win32gui.ChildWindowFromPointEx(h, (px, py), win32con.CWP_ALL)
                if not ch or ch == h:
                    break
                scr = win32gui.ClientToScreen(h, (px, py))
                px, py = win32gui.ScreenToClient(ch, scr)
                h = ch
            win32gui.SendMessage(h, win32con.WM_SETTEXT, 0, target)
            time.sleep(0.3)
            if self._item_read(dlg, key).strip() == target.strip():
                return True
        except Exception:
            pass
        return False

    def _item_set_combo(self, dlg, key: str, value: str) -> bool:
        """下拉框（单股/双股、重量单位、件数单位）：聚焦后展开按序号选中目标项。"""
        import pyautogui
        c = self._item_ctl(dlg, key)
        if c is None:
            return False
        if self._item_read(dlg, key).strip() == value:
            return True
        r = c.BoundingRectangle
        for i in range(1, 4):
            self._force_front(dlg.NativeWindowHandle, maximize=False, pin=True)
            pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
            time.sleep(0.3)
            pyautogui.hotkey("alt", "down")
            time.sleep(0.6)
            for _ in range(i):
                pyautogui.press("down")
                time.sleep(0.12)
            pyautogui.press("enter")
            time.sleep(0.4)
            got = self._item_read(dlg, key).strip()
            if got == value:
                return True
            if got:  # 选中了别的项，下一轮从头再试
                pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                time.sleep(0.2)
                pyautogui.hotkey("alt", "down")
                time.sleep(0.5)
                pyautogui.press("home")
                time.sleep(0.15)
                pyautogui.press("enter")
                time.sleep(0.3)
        return False

    def _item_pick_books(self, dlg, name: str) -> bool:
        """『存货档案』参照框：先试直接写值，不行就走『打开』参照弹窗选已存在档案。"""
        import pyautogui
        c = self._item_ctl(dlg, "tBookS")
        if c is None:
            return False
        if self._item_set_text(dlg, "tBookS", name):
            if self._item_read(dlg, "tBookS").strip() == name:
                return True
        r = c.BoundingRectangle
        self._force_front(dlg.NativeWindowHandle, maximize=False, pin=True)
        pyautogui.click(r.right - 8, (r.top + r.bottom) // 2)
        time.sleep(1.2)
        popup = self._find_ref_popup()
        if popup is not None:
            kw = name.replace(" ", "")
            if self._pick_in_ref_popup(popup, kw):
                time.sleep(0.5)
                return self._item_read(dlg, "tBookS").strip() == name
        return False

    def add_item_detail(self, item: dict) -> dict:
        """在『存货明细配置』页新建一条存货明细档案（批次级）。

        item 字段：batch_no、grade、remark（半消光/全消光…）、spec（88dt/72f）、
        brand（厂家）、fixed_weight（定重，可为 None）。返回 {"ok","msg","batch"}。
        """
        import pyautogui
        batch = str(item.get("batch_no") or "").strip()
        remark = str(item.get("remark") or item.get("note") or "").strip()
        spec = str(item.get("spec") or "").strip()
        book = f"{remark} {spec}".strip()
        fw = item.get("fixed_weight")
        if not batch or not spec:
            return {"ok": False, "batch": batch, "msg": "批号或规格为空，无法新建存货档案"}

        self._open_item_config_page()
        main_h = self.main.NativeWindowHandle
        return self._add_item_detail_inner(item, batch, book, remark, spec, fw)

    def _add_item_detail_inner(self, item, batch, book, remark, spec, fw) -> dict:
        import pyautogui
        add = self.main.ButtonControl(searchDepth=12, Name="添加")
        if not add.Exists(2):
            return {"ok": False, "batch": batch, "msg": "没找到『添加』按钮（未在存货明细配置页？）"}
        r = add.BoundingRectangle
        for _ in range(2):
            self._force_front(self.main.NativeWindowHandle, maximize=True, pin=True)
            pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
            time.sleep(2.0)
            dlg = self._item_dlg(retries=2)
            if dlg is not None:
                break
        else:
            return {"ok": False, "batch": batch, "msg": "没弹出『明细保存』窗"}

        self._force_front(dlg.NativeWindowHandle, maximize=False, pin=True)
        time.sleep(0.4)
        steps = []
        if book:
            steps.append(("存货档案", self._item_pick_books(dlg, book)))
        steps.append(("批次", self._item_set_text(dlg, "tBatch", batch)))
        steps.append(("等级", self._item_set_text(dlg, "tGrade", str(item.get("grade") or ""))))
        steps.append(("打印名称", self._item_set_text(dlg, "tPrintName", remark)))
        steps.append(("打印规格", self._item_set_text(dlg, "tPrintStd", spec)))
        steps.append(("品牌", self._item_set_text(dlg, "tCBrand", str(item.get("brand") or ""))))
        steps.append(("单股双股", self._item_set_combo(dlg, "tTwins", "单股")))
        steps.append(("重量单位", self._item_set_combo(dlg, "tUnitM", "KG")))
        steps.append(("件数单位", self._item_set_combo(dlg, "tUnitS", "包")))
        if fw:
            steps.append(("单位换算", self._item_set_text(dlg, "tProportion", fw)))
        bad = [n for n, ok in steps if not ok]
        if bad:
            try:
                dlg.GetWindowPattern().Close()
            except Exception:
                pass
            return {"ok": False, "batch": batch,
                    "msg": "档案字段没填上：" + "、".join(bad) + "（请手工新建该批号档案）"}

        # 保存并关闭：物理点击失败再试 UIA Invoke
        self._force_front(dlg.NativeWindowHandle, maximize=False, pin=True)
        save_btn = dlg.ButtonControl(searchDepth=14, Name="保存并关闭")
        gone = False
        for attempt in range(3):
            if save_btn.Exists(1):
                rr = save_btn.BoundingRectangle
                pyautogui.click((rr.left + rr.right) // 2, (rr.top + rr.bottom) // 2)
            time.sleep(2.5)
            h = find_window_by_title(self.ITEM_DLG_TITLE)
            if not h:
                gone = True
                break
            try:
                save_btn.GetInvokePattern().Invoke()
                time.sleep(1.5)
            except Exception:
                pass
        if not gone and find_window_by_title(self.ITEM_DLG_TITLE):
            # 可能有提示框（重复/必填），读一下再关
            msg = "保存后『明细保存』窗仍在，可能字段校验未通过"
            return {"ok": False, "batch": batch, "msg": msg}

        self._force_front(self.main.NativeWindowHandle, maximize=True)
        return {"ok": True, "batch": batch, "msg": f"已新建存货档案 {book} / 批次 {batch}"}

    # ==================== 打开已有单 · 比对改单（采购/调拨共用） ====================
    @staticmethod
    def _norm_batch(v) -> str:
        return re.sub(r"\s+", "", str(v or "")).upper()

    def _list_doc_rows(self, list_name=None) -> list:
        """枚举列表可视行，返回 [{row, doc_no, batch, pieces, weight, status, detail_rect}]。"""
        list_name = list_name or self.LIST_NAME
        child = self._find_mdi_child(list_name) or self._find_non_main_child(list_name)
        if child is None:
            return []
        raw = {}
        def walk(x, d=0):
            if d > 14:
                return
            try:
                if x.ControlTypeName == "DataItemControl":
                    m = re.match(r"^(.+?)\s*row\s*(\d+)\s*$", (x.Name or "").strip())
                    if m:
                        col, rn = m.group(1).strip(), int(m.group(2))
                        try:
                            val = x.GetValuePattern().Value
                        except Exception:
                            val = None
                        raw.setdefault(rn, {})[col] = {"value": val, "rect": x.BoundingRectangle}
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(child)
        rows = []
        for rn, cols in raw.items():
            def g(col):
                v = cols.get(col, {})
                return v.get("value"), v.get("rect")
            doc_no, _ = g("单据号")
            batch, _ = g("批号")
            pieces, _ = g("件数")
            weight, _ = g("重量")
            status, _ = g("单据状态")
            supplier, _ = g("供应商")
            _, detail_rect = g("详情")
            rows.append({"row": rn, "doc_no": doc_no, "batch": batch,
                         "pieces": self._to_float(pieces), "weight": self._to_float(weight),
                         "status": status, "supplier": supplier, "detail_rect": detail_rect})
        return rows

    def unapprove(self):
        """对已审核单点工具栏『弃审』，取消审核以便修改。"""
        self._click_toolbar_button("弃审", "toolbar_unapprove")
        time.sleep(0.6)
        self._shot("unapproved")
        print("  [弃审] 已取消审核，可修改单据。")

    def match_doc_by_supplier(self, supplier: str):
        """在今日已有单据里按供应商（厂家）匹配一张；命中返回行 dict，否则 None。
        同厂家新增批号规格时并入这张单，不另起新单。"""
        want = self._norm(supplier)
        for r in self._list_doc_rows():
            if self._norm(r.get("supplier")) == want:
                return r
        return None

    def open_existing_doc(self, doc_no: str = None, unapprove: bool = True) -> dict:
        """打开列表里已有入库单（默认今日第一张）；unapprove=True 时若已审核先弃审。
        页面已在列表时不再整页导航，直接定位该行；列表可视区没有时翻页按单号找。
        返回命中行信息；unapprove=False 时保持原审核状态，供修改前先校验明细。"""
        import pyautogui
        _child = self._find_mdi_child(self.LIST_NAME) or self._find_non_main_child(self.LIST_NAME)
        if _child is None:
            self.navigate_to(self.LIST_NAME)
            time.sleep(0.8)
            _child = self._find_mdi_child(self.LIST_NAME) or self._find_non_main_child(self.LIST_NAME)
        if _child is None:
            raise RuntimeError(f"找不到列表窗『{self.LIST_NAME}』，无法打开已有单据")
        # 必须真正切到目标 MDI 页签最前，否则点击『详情』会落到前台另一个列表上
        self._force_front(int(self.main.NativeWindowHandle), maximize=True)
        time.sleep(0.12)
        if int(getattr(_child, "NativeWindowHandle", 0) or 0) != int(getattr(self.main, "NativeWindowHandle", 0) or 0):
            if not self._activate_mdi_child(_child):
                raise RuntimeError(f"目标列表页签『{self.LIST_NAME}』未能切到最前，无法打开已有单据")
        time.sleep(0.3)
        rows = self._list_doc_rows()
        if not rows:
            raise RuntimeError("列表里没有可打开的入库单")
        target = None
        if doc_no:
            want = str(doc_no).strip()
            for r in rows:
                if str(r.get("doc_no") or "").strip() == want:
                    target = r
                    break
            if target is None:
                try:
                    target = self._find_list_row_by_doc(want)
                except Exception as fe:
                    print(f"  [并单] 翻页查找原单 {want} 失败：{fe}")
        else:
            target = rows[0]
        if target is None:
            raise RuntimeError(f"列表里找不到单据 {doc_no}")
        rect = target.get("detail_rect")
        if rect is None:
            raise RuntimeError("未取到详情链接矩形")
        pyautogui.click((rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2)
        # 轮询等单据窗出现（最长 4 秒），避免固定 2 秒不够/过慢
        end = time.time() + 4.0
        self.doc_hwnd = None
        while time.time() < end:
            self.doc_hwnd = self._find_child_hwnd(self.DOC_TITLE)
            if self.doc_hwnd:
                break
            time.sleep(0.3)
        if not self.doc_hwnd:
            raise RuntimeError("点详情后未打开单据窗")
        self._force_front(self.doc_hwnd, maximize=False)
        time.sleep(0.35)
        self.current_doc = target["doc_no"]
        st = str(target.get("status") or "").strip()
        is_approved = (any(w in st for w in ("审核通过", "已审核", "已审"))
                       and not any(w in st for w in ("待审核", "未审核", "未审", "弃审")))
        if is_approved and unapprove:
            print(f"  单据 {target['doc_no']} 已审核，先弃审")
            self.unapprove()
            target["status_before_unapprove"] = st
            target["status"] = "待审核(已弃审)"
            time.sleep(0.4)
        return target

    def _adjust_row(self, cols: dict, item: dict):
        """把已有明细行的件数/重量改成清单值，回读该行控件校验。返回是否回读一致。"""
        rect = cols["批号"]["rect"]
        qy = (rect.top + rect.bottom) // 2
        want_p = self._to_float(item["pieces"])
        want_w = self._to_float(item["weight"])
        cur_p = self._to_float(cols.get("件数", {}).get("value"))
        cur_w = self._to_float(cols.get("重量", {}).get("value"))
        if cur_p is None or abs(cur_p - want_p) > 1e-6:
            pstr = str(int(want_p)) if float(want_p).is_integer() else f"{want_p}"
            self._set_cell_qty(cols["件数"]["rect"], pstr)
            time.sleep(0.35)
        if want_w and (cur_w is None or abs(cur_w - want_w) > 1e-4):
            wstr = f"{want_w:.2f}".rstrip("0").rstrip(".")
            wr = cols.get("重量", {}).get("rect")
            if wr is not None and getattr(wr, "right", 0) > getattr(wr, "left", 0):
                self._set_cell_qty(wr, wstr)
            else:
                self._fill_qty(self.anc["in_weight_col_x"], qy, wstr)
            time.sleep(0.35)
        # 回读原行控件（不按批号重新遍历，避免同批号 AA/A 串到邻行）
        pc = cols.get("件数", {}).get("control")
        wc = cols.get("重量", {}).get("control")
        ap = aw = None
        try:
            ap = self._to_float(pc.GetValuePattern().Value)
        except Exception:
            pass
        try:
            aw = self._to_float(wc.GetValuePattern().Value)
        except Exception:
            pass
        ok = (ap is not None and abs(ap - want_p) < 1e-6
              and aw is not None and abs(aw - want_w) < 1e-4)
        print(f"  [比对] {item['batch_no']} {item.get('grade')}: 件数 {cur_p}→{ap} "
              f"重量 {cur_w}→{aw} {'OK' if ok else '不符!'}")
        if not ok:
            self.warnings.append(f"批次 {item['batch_no']} 改后回读件数/重量不符，请人工复核")
        return ok

    def reconcile_doc(self, items: list):
        """按清单比对已有单：批号+等级定位行；同批号改件数重量，缺行补录，多余批号告警。"""
        existing = self._detail_cells()
        exist_rows = []
        for rn, cols in existing.items():
            bv = cols.get("批号")
            if not bv:
                continue
            exist_rows.append({
                "rn": rn, "cols": cols,
                "batch": self._norm_batch(bv["value"]),
                "grade": str(cols.get("等级", {}).get("value") or "").strip(),
            })
        used = [False] * len(exist_rows)
        for item in items:
            k = self._norm_batch(item["batch_no"])
            g = str(item.get("grade") or "").strip()
            # 优先批号+等级匹配，找不到再退回批号匹配；已用行不再复用
            idx = None
            for i, r in enumerate(exist_rows):
                if not used[i] and r["batch"] == k and self._grade_eq(r["grade"], g):
                    idx = i
                    break
            if idx is None:
                for i, r in enumerate(exist_rows):
                    if not used[i] and r["batch"] == k:
                        idx = i
                        break
            if idx is None:
                print(f"  [补录] 旧单无 {item['batch_no']}，新增明细行")
                self.enter_one_inbound(item, 0)
                continue
            used[idx] = True
            self._adjust_row(exist_rows[idx]["cols"], item)
        for i, r in enumerate(exist_rows):
            if not used[i]:
                bv = r["cols"].get("批号", {}).get("value")
                self.warnings.append(f"旧单存在清单未含的批号 {bv}，请人工核对是否删除")

    def audit_inbound(self, items: list) -> dict:
        """录入后自检：回读当前单明细，按 批号+等级 匹配清单，核对件数/重量。
        返回 {doc, ok, mismatch, missing, extra}，供录入完成后汇总报告不符项。"""
        existing = self._detail_cells()
        want_slot = ((self.full_cfg or {}).get("fixed_outbound", {}).get("slot")
                     or (self.full_cfg or {}).get("inbound_warehouse")
                     or "华茂原料仓库-玻璃厂")
        doc_rows = []
        for cols in existing.values():
            b = cols.get("批号", {}).get("value")
            if not b or not str(b).strip():
                continue  # 跳过空白网格行
            g = cols.get("等级", {}).get("value")
            p = self._to_float(cols.get("件数", {}).get("value"))
            w = self._to_float(cols.get("重量", {}).get("value"))
            sv = cols.get("货位", {}).get("value")
            doc_rows.append({"batch": self._norm_batch(b), "grade": str(g or "").strip(),
                             "pieces": p, "weight": w, "slot": str(sv or ""), "cols": cols})
        used = [False] * len(doc_rows)
        ok, mismatch, missing, extra = [], [], [], []
        for item in items:
            k = self._norm_batch(item["batch_no"])
            want_p = self._to_float(item.get("pieces"))
            want_w = self._to_float(item.get("weight"))
            want_g = str(item.get("grade") or "").strip()
            idx = None
            for i, d in enumerate(doc_rows):
                if not used[i] and d["batch"] == k and d["grade"] == want_g:
                    idx = i; break
            if idx is None:
                for i, d in enumerate(doc_rows):
                    if not used[i] and d["batch"] == k:
                        idx = i; break
            if idx is None:
                missing.append({"batch": item["batch_no"], "grade": item.get("grade", ""),
                                "pieces": want_p, "weight": want_w})
                continue
            used[idx] = True
            d = doc_rows[idx]
            p_ok = d["pieces"] is not None and abs(d["pieces"] - want_p) < 1e-6
            w_ok = (want_w is None or want_w <= 0 or
                    (d["weight"] is not None and abs(d["weight"] - want_w) <= max(0.02 * want_w, 0.01)))
            slot_ok = (not want_slot) or (want_slot in d["slot"])
            if p_ok and w_ok and slot_ok:
                ok.append(item)
            else:
                mismatch.append({"batch": item["batch_no"], "grade": item.get("grade", ""),
                                 "doc_pieces": d["pieces"], "want_pieces": want_p,
                                 "doc_weight": d["weight"], "want_weight": want_w,
                                 "doc_slot": d["slot"], "want_slot": want_slot,
                                 "slot_ok": slot_ok})
        for i, d in enumerate(doc_rows):
            if not used[i]:
                extra.append({"batch": d["batch"], "grade": d["grade"],
                              "pieces": d["pieces"], "weight": d["weight"], "slot": d["slot"]})
        return {"doc": doc_rows, "ok": ok, "mismatch": mismatch,
                "missing": missing, "extra": extra}

    @staticmethod
    def _rect4(r):
        """兼容 uiautomation Rect（.left/.top…）与 DocGrid 的 (l,t,r,b) 元组。"""
        if hasattr(r, "left"):
            return r.left, r.top, r.right, r.bottom
        return r[0], r[1], r[2], r[3]

    def _fill_slot_row(self, row: dict, slot_name: str, tag: str = "", win=None) -> bool:
        """对已定位到的明细行填货位（下拉选指定货位并回读）。row 为该行 cols。"""
        import pyautogui
        if "货位" not in row:
            self.warnings.append("未定位到货位格，请手工选货位")
            return False
        slot_rect = row["货位"]["rect"]
        sl, st, sr, sb = self._rect4(slot_rect)
        cur = str(row["货位"].get("value") or "")
        if slot_name in cur:
            print(f"    [货位] {tag} 已是 {cur}")
            return True
        cy = (st + sb) // 2
        cx = (sl + sr) // 2
        # 实测：单击货位格中心即展开内联下拉；Alt+↓ 反而会收起下拉，勿用。
        pyautogui.click(cx, cy)
        self._t_sleep("slot_open")
        self._shot(f"slot_open_{tag}")
        # 下拉选项是自绘 TreeItem（表头“货位名”在其上一行）。优先按货位名命中真实节点矩形，
        # 找不到再退回第一个非表头节点，最后按格底下方一行的坐标兜底。
        opt_rect = self._find_slot_tree_item(win=win, slot_name=slot_name)
        if opt_rect is not None:
            ox, oy = (opt_rect.left + opt_rect.right) // 2, (opt_rect.top + opt_rect.bottom) // 2
        else:
            ox, oy = cx, sb + 30
        pyautogui.click(ox, oy)
        self._t_sleep("slot_pick")
        # 选中后回车确认并点同行件数格失焦，把值提交进行数据源（否则保存会丢）
        pyautogui.press("enter")
        self._t_sleep("slot_pick")
        fz = row.get("件数")
        if fz is not None:
            fl, ft, fr, fb = self._rect4(fz["rect"])
            pyautogui.click((fl + fr) // 2, (ft + fb) // 2)
            self._t_sleep("slot_pick")
        self._shot(f"slot_pick_{tag}")
        # 回读确认（按同一行 Y 坐标匹配，避免同批号多行串到邻行）
        got = ""
        target_y = cy
        for rn, cols in self._detail_cells(win).items():
            bv = cols.get("批号") or cols.get("批次")
            if bv is None or tag not in re.sub(r"\s+", "", str(bv["value"] or "")).upper():
                continue
            try:
                br = cols.get("批号", {}).get("rect")
                bl, bt, b_right, bb = self._rect4(br)
                if abs(((bt + bb) // 2) - target_y) > 18:
                    continue
            except Exception:
                pass
            got = str(cols.get("货位", {}).get("value") or "")
            if slot_name in got:
                print(f"    [货位] {tag} 货位={got}")
                self._t_report("slot_open", True); self._t_report("slot_pick", True)
                return True
        self.warnings.append(f"批次 {tag} 货位未选中（当前 {got or '空'}），请手工补")
        self._t_report("slot_open", False); self._t_report("slot_pick", False)
        return False

    def _find_slot_tree_item(self, win=None, slot_name: str = ""):
        """在当前单据窗（及前台弹窗）里找货位下拉的 TreeItem 节点，返回其 BoundingRectangle。"""
        try:
            import uiautomation as ua
            roots = []
            if win is not None:
                roots.append(win)
            elif getattr(self, "doc_hwnd", None):
                roots.append(ua.ControlFromHandle(self.doc_hwnd))
            try:
                import win32gui
                fg = win32gui.GetForegroundWindow()
                if fg and all(int(getattr(r, "NativeWindowHandle", 0) or 0) != int(fg) for r in roots):
                    roots.append(ua.ControlFromHandle(fg))
            except Exception:
                pass
            found = []

            def walk(x, d=0):
                if d > 12:
                    return
                try:
                    if x.ControlTypeName == "TreeItemControl":
                        r = x.BoundingRectangle
                        if r.right > r.left and r.bottom > r.top:
                            found.append((str(x.Name or "").strip(), r))
                            return
                    for ch in x.GetChildren():
                        walk(ch, d + 1)
                except Exception:
                    pass

            for root in roots:
                walk(root)
            want = re.sub(r"\s+", "", str(slot_name or ""))
            if want:
                for nm, r in found:
                    if want in re.sub(r"\s+", "", nm):
                        return r
            for nm, r in found:
                if nm and "货位名" not in nm:
                    return r
            return found[0][1] if found else None
        except Exception:
            return None

    def _fill_slot(self, batch_no: str, slot_name: str) -> bool:
        """按批号定位明细行并填货位（入库/调拨入库都要选）。"""
        cells = self._detail_cells()
        row = None
        for rn, cols in cells.items():
            bv = cols.get("批号")
            if bv is not None and batch_no in re.sub(r"\s+", "", str(bv["value"] or "")).upper():
                row = cols
                break
        if row is None:
            self.warnings.append(f"批次 {batch_no} 未定位到货位格，请手工选货位")
            return False
        return self._fill_slot_row(row, slot_name, batch_no)

    def _ensure_outbound_row_slot(self, item: dict, line_no: int, log=print,
                                  kind: str = "outbound", win=None) -> str:
        """出库单/补平单新增一行后强制确认货位：空货位自动下拉选统一货位并回读；
        连续 3 次仍选不上则抛错阻断保存/审核（空货位 POC 审核本来也会被拦截）。"""
        slot = self._outbound_slot_name()
        if not slot:
            return ""
        import pyautogui
        grid = self._make_grid(log, win=win)
        hwnd = win.NativeWindowHandle if win is not None else self.doc_hwnd
        self._force_front(hwnd, maximize=False)
        last_got = ""
        for attempt in range(1, 4):
            idx, vals = self._locate_bottom_target(grid, item)
            if idx is None:
                raise RuntimeError(f"第{line_no}行未定位到货位格（无法确认货位）")
            got = self._row_col(vals, "货位")
            last_got = got
            if slot in got:
                if attempt == 1:
                    log(f"  第{line_no}行货位={got} ✔")
                else:
                    log(f"  第{line_no}行货位已补选={got} ✔")
                return got
            log(f"  第{line_no}行货位为空/不符（当前={got or '空'}），自动选货位「{slot}」…")
            try:
                self._fill_slot_row(vals, slot, tag=str(item.get("batch_no") or ""), win=win)
            except Exception as e:
                log(f"  [货位] 第{line_no}行下拉选择异常：{type(e).__name__}: {e}")
            time.sleep(0.3)
            idx2, vals2 = self._locate_bottom_target(grid, item)
            got2 = self._row_col(vals2, "货位") if vals2 else ""
            if slot in got2:
                log(f"  第{line_no}行货位已补选={got2} ✔")
                return got2
            last_got = got2 or last_got
            try:
                pyautogui.press("esc")
            except Exception:
                pass
            time.sleep(0.25)
        raise RuntimeError(f"第{line_no}行货位未选中（当前={last_got or '空'}，期望={slot}），已停止且禁止保存")

    def close_doc(self):
        if self.doc_hwnd:
            self._close_win(self.doc_hwnd)
            self.doc_hwnd = None


class PocTransferClient(PocInboundClient):
    """调拨入库（其它入库·调拨转入）写单。

    与采购入库的差异：
    - 列表走『原料其它入库列表』，单据窗标题『原料入库-其他』；
    - 新增空白单默认 入库类型=调拨入库、入库打印=原料调拨入库单、调入仓=玻璃厂，均无需再选；
    - 基础信息只需补 操作人 与 调拨出库仓库（调出仓按来源：抱古/狮子山）；无供应商；
    - 明细弹窗搜批号→勾选→确认带回→填件数，复用父类 enter_one_inbound。
    """

    LIST_NAME = "原料其它入库列表"
    DOC_TITLE = "原料入库-其他"
    DLG_TITLE = "查询"

    def __init__(self, cfg: dict, anchors: dict, full_cfg: dict = None):
        super().__init__(cfg, anchors, full_cfg)
        # 拷贝一份锚点，避免改动全局；调拨单明细列布局与采购单不同，覆盖件数/重量列中心 X
        self.anc = dict(anchors)
        self.anc["in_qty_col_x"] = 1617
        self.anc["in_weight_col_x"] = 1812
        anch = (self.full_cfg or {}).get("anchors", {}).get("transfer_doc", {})
        self.doc_anc = anch
        # 扁平化工具栏坐标，供 _click_toolbar_button 兜底；transfer_doc 未配 toolbar 时借其它入库单坐标
        tb = anch.get("toolbar", {})
        if not tb:
            tb = (self.full_cfg or {}).get("anchors", {}).get("other_in_doc", {}).get("toolbar", {})
        for _key in ("save", "approve", "unapprove"):
            if _key in tb:
                self.doc_anc[f"toolbar_{_key}"] = tuple(tb[_key])

    # ---- 参照弹窗选一行：match(名称)->bool；exact=False 时按包含匹配 ----
    def _pick_transfer_ref(self, open_btn, match, label: str, exact: bool = False) -> bool:
        import pyautogui
        # 参照打开按钮：先截屏识别动作文字（打开/选择/…）再点，位置变了也能找到；识别不到回退锚点
        self._vision_click(["打开", "选择", "参照", "…", "..."], anchor=open_btn,
                           hwnd=getattr(self, "doc_hwnd", None), label=f"调拨参照_{label}",
                           retries=0, settle=False)
        self._t_wait("ref_popup", lambda: self._topmost_popup() is not None, timeout=2.5)
        pop = self._topmost_popup()
        if pop is None:
            self.warnings.append(f"「{label}」参照弹窗未弹出，请手工补选")
            self._t_report("ref_popup", False)
            return False
        rows = self._popup_rows(pop)
        hit = None
        names = []
        for i, r in enumerate(rows):
            raw = r.get("名称", {}).get("value")
            name = str(raw or "").strip()
            names.append(name)
            if not name:
                continue
            ok = (name == str(match).strip()) if exact else match(name)
            if ok:
                hit = i
                break
        print(f"  [{label}] 参照可见档: {names}")
        if hit is None:
            try:
                cancel = pop.ButtonControl(searchDepth=8, Name="取消")
                if cancel.Exists(0.5):
                    cancel.Click()
                else:
                    pyautogui.press("escape")
            except Exception:
                pyautogui.press("escape")
            time.sleep(0.4)
            self.warnings.append(f"「{label}」参照里没找到匹配项，可见档: {names}，请手工补选")
            self._t_report("ref_popup", False)
            return False
        self._dblclick_row(pop, hit)
        self._wait_popup_close(1.5)
        chosen = rows[hit].get("名称", {}).get("value")
        print(f"  {label}已选：{chosen}")
        self._t_report("ref_popup", True)
        return True

    # ---- 开一张新的调拨入库单 ----
    def open_new_transfer(self, out_wh: str):
        import pyautogui

        # 只清残留单据窗/弹窗，保留已有列表页签（不关闭列表工作区）
        self._close_doc_windows()
        self._force_front(self.main.NativeWindowHandle, maximize=True)
        time.sleep(0.4)

        self.ensure_list_page(self.LIST_NAME, timeout=self.LIST_PAGE_READY_TIMEOUT,
                              retries=self.LIST_PAGE_READY_RETRIES, allow_reuse=True,
                              log=self._ensure_log(), raise_on_fail=True)
        child = self._find_mdi_child(self.LIST_NAME) or self._find_non_main_child(self.LIST_NAME)
        if child is None:
            raise ListPageNotReadyError(f"POC 主窗口未就绪：列表页未就绪",
                                        info={"list_name": self.LIST_NAME, "ok": False, "reason": "主窗口未找到"})
        if not self._activate_mdi_child(child):
            raise RuntimeError(f"目标列表页签『{self.LIST_NAME}』未能切到最前，无法新增调拨单")
        time.sleep(0.4)

        add = self.full_cfg["anchors"]["list_add_btn"][self.LIST_NAME]
        # 列表页【新增】按钮：截屏识别按钮文字再点击（限定列表窗，优先靠上），识别不到回退锚点
        self._vision_click(["新增"], anchor=add, hwnd=child.NativeWindowHandle,
                           label=f"列表新增_{self.LIST_NAME}", retries=1, prefer="top", settle=False)
        time.sleep(2.0)
        self.doc_hwnd = self._wait_win(self.DOC_TITLE, 4.0)
        if not self.doc_hwnd:
            raise RuntimeError("点【新增】后没弹出『原料入库-其他』调拨单据窗")
        self._force_front(self.doc_hwnd, maximize=False)
        time.sleep(0.4)
        pyautogui.click(960, 540)  # 点空白处让焦点落在单据上
        time.sleep(0.2)

        anch = self.doc_anc
        operator = (self.full_cfg or {}).get("fixed_outbound", {}).get("operator", "玻璃厂生产公用")
        if operator:
            self._pick_transfer_ref(anch["operator_open_btn"],
                                    lambda n: operator in n, "操作人")
        if out_wh:
            wh_suffix = out_wh.split("-")[-1] if "-" in out_wh else out_wh
            self._pick_transfer_ref(
                anch["out_warehouse_open_btn"],
                lambda n: ("原料仓库" in n) and (wh_suffix in n),
                "调拨出库仓库")
        self._clear_remark()
        self._shot("transfer_doc_open")
        return True

    # ---- 录一条明细：复用父类弹窗带回/填件数；补货位；调拨单重量不自动带出时手填 ----
    def enter_one_inbound(self, item: dict, line_no: int):
        super().enter_one_inbound(item, line_no)
        want_w = self._to_float(item.get("weight"))
        if not (want_w and want_w > 0):
            return
        got_w = self._read_in_weight(item.get("batch_no"))
        if got_w is not None and abs(got_w) >= 1e-9:
            return  # 重量已自动带出，无需手填
        rect = self._find_batch_row_rect(item.get("batch_no"))
        if rect is None:
            self.warnings.append(f"批次 {item.get('batch_no')} 未定位到明细行，重量请手工补")
            return
        qy = (rect.top + rect.bottom) // 2
        wstr = f"{want_w:.2f}".rstrip("0").rstrip(".")
        self._fill_qty(self.anc["in_weight_col_x"], qy, wstr)
        time.sleep(0.4)
        self._shot(f"transfer_weight_{line_no}")
        after = self._read_in_weight(item.get("batch_no"))
        print(f"    [重量手填] {item.get('batch_no')} 重量={after}（清单 {want_w}）")
        # 手填成功后，移除父类在重量自动带出前产生的“重量不符”时序告警
        batch = item.get("batch_no")
        self.warnings = [w for w in self.warnings if not (batch and batch in w and "重量" in w)]

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", default=DEFAULT_CFG)
    ap.add_argument("--excel", help="覆盖配置里的 Excel 路径")
    ap.add_argument("--sheet", help="覆盖页签名")
    ap.add_argument("--apply", action="store_true", help="真正连接 POC 操作（默认空跑）")
    ap.add_argument("--save", action="store_true", help="录入后保存单据")
    ap.add_argument("--approve", action="store_true", help="保存后审核（高风险）")
    ap.add_argument("--limit", type=int, default=0, help="只录前 N 条（试录用，0=全部）")
    args = ap.parse_args()

    cfg = load_config(args.config)
    if args.excel:
        cfg["excel_path"] = args.excel
    if args.sheet:
        cfg["sheet_name"] = args.sheet
    rt = cfg["runtime"]
    rt["dry_run"] = not args.apply
    rt["save_document"] = args.save
    rt["approve_document"] = args.approve

    if not os.path.exists(cfg["excel_path"]):
        print(f"[阻塞] 找不到出库表文件：{cfg['excel_path']}")
        sys.exit(2)

    rows = read_outbound_rows(cfg)
    if args.limit > 0:
        rows = rows[:args.limit]

    print(f"共解析到 {len(rows)} 条待出库明细：")
    tp = tw = 0.0
    for x in rows:
        print(f"  行{x['row']:>3} {x['brand']:<8} 批号={x['batch_no']:<18} "
              f"件数={x['pieces']:<6} 重量={x['weight']:<10} {x['spec']} {x['grade']} {x['remark']}")
        tp += x["pieces"] or 0; tw += x["weight"] or 0
    print(f"合计：件数 {tp:.2f}，重量 {tw:.2f}")

    checklist = os.path.join(HERE, "出库核对清单.csv")
    export_checklist(rows, checklist)
    print(f"核对清单已导出：{checklist}")

    if rt["dry_run"]:
        print("\n[空跑结束] 未连接 POC。核对清单无误后，先 --apply --limit 1 试录一条。")
        return

    client = PocClient(rt, ANCHORS, full_cfg=cfg)
    client.attach()
    client.open_new_outbound()
    for i, item in enumerate(rows, 1):
        client.enter_one(item, i)
    client.save()
    client.approve()
    print("\n[完成] 流程结束。")


if __name__ == "__main__":
    main()
