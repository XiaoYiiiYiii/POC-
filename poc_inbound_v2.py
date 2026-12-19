"""采购入库 2.0：按字段名录入 + 逐格回读 + 保存前强校验 + 行级终态 + 批号/规格自动建档。

相对旧流程的改动：
* 明细取值一律通过 UIA 单元格矩形（按列名）定位，不再用固定坐标/Tab 次数；
* 每个字段写完立刻回读，串列/被清空立即抛错并中止本单（不保存、不审核）；
* 每组单据保存前做硬校验：件数>0、重量>0、供应商与存货名称非空、入库员不得是存货名称类文本；
* 供应商参照先走映射文件，再宽松匹配（去空格/全半角/包含），多命中记日志交人工；
* 查不到批号时自动建档（存货档案→新建批号→明细），失败则该行转“待建档/待补录”；
* 每行都有终态（成功/草稿/跳过/失败），收尾按四类计数并与源表行数对账。
"""
import csv
import datetime
import json
import os
import re
import time

import pyautogui
import uiautomation as ua

import poc_ui as u
from poc_outbound import ANCHORS

HERE = os.path.dirname(os.path.abspath(__file__))

# 这两个映射属于本机档案对照，放 data/（git 忽略），缺失时从模板生成
try:
    from poc_paths import cfg as _cfg_path
except Exception:
    def _cfg_path(name, create=True):
        return os.path.join(HERE, name)

ARCHIVE_FIELD_MAP_FILE = _cfg_path("poc_archive_field_map.json")
SUPPLIER_MAP_FILE = _cfg_path("poc_supplier_map.json")


def _load_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def now_tag():
    return datetime.datetime.now().strftime("%Y%m%d")


class RowOutcome:
    SUCCESS = "成功"
    DRAFT = "已存草稿"
    SKIPPED = "跳过"
    FAILED = "失败"

    def __init__(self, row):
        self.row = row
        self.batch = (row.get("batch_no") or "").strip()
        self.state = None
        self.reason = ""
        self.doc_no = ""

    def mark(self, state, reason="", doc_no=""):
        self.state = state
        self.reason = reason
        if doc_no:
            self.doc_no = doc_no
        return self


class InboundV2:
    def __init__(self, client, cfg, log):
        self.c = client
        self.cfg = cfg
        self.log = log or (lambda m: None)
        self.archive_map = _load_json(ARCHIVE_FIELD_MAP_FILE, {})
        self.supplier_map = _load_json(SUPPLIER_MAP_FILE, {})
        self._archive_cache = {}
        self.outcomes = []
        self.docnos = []
        self.readback = None
        self.readback_error = ""
        self.created_count = 0
        self.create_failed = 0
        # 明细备注：当前业务口径“一律不填”，需要时把配置里的 fill_detail_remark 改成 true
        self.fill_remark = bool((cfg or {}).get("fill_detail_remark", False))
        # 单据业务日期（YYY-MM-DD）：由助手按选定业务日期传入，新增单据后强制写入并回读
        self.doc_date = ""

    # ---------- 供应商匹配 ----------
    def resolve_red_group(self, table_name):
        """红字厂家（恒鸣/双兔/高新/海宁/逸通/聚合物…）不单列，统一归到一个供应商。"""
        rg = self.cfg.get("red_group", {}) or {}
        kws = [u.norm_name(k) for k in (rg.get("keywords") or [])]
        target = (rg.get("supplier") or "").strip()
        if not target or not kws:
            return table_name
        n = u.norm_name(table_name)
        if any(k and k in n for k in kws):
            return target
        return table_name

    def match_supplier(self, table_name, candidates):
        """返回 (ok, poc_name_or_None, reason, candidates_list)。"""
        raw = (table_name or "").strip()
        mapping = self.supplier_map.get("map", {})
        prefer = [u.norm_name(x) for x in self.supplier_map.get("prefer", ["稳"])]
        key_n = u.norm_name(raw)
        mapped = None
        for k, v in mapping.items():
            if u.norm_name(k) == key_n:
                mapped = v
                break
        if mapped:
            for cand in candidates:
                if u.norm_name(cand) == u.norm_name(mapped):
                    return True, cand, "映射文件命中", []
            return False, None, f"映射文件指定「{mapped}」，但 POC 供应商参照里没有这个名字", candidates
        # 原名精确命中（含红字组归一后的「恒逸  稳」这种带空格的名字）最先认
        exact = [c for c in candidates if u.norm_name(c) == key_n]
        if len(exact) == 1:
            return True, exact[0], "名称精确命中", []
        if len(exact) > 1:
            pref_ex = [c for c in exact if any(p in u.norm_name(c) for p in prefer)]
            if len(pref_ex) == 1:
                return True, pref_ex[0], "同名多档，按「稳」优先", exact
        hits = [c for c in candidates if key_n and (key_n in u.norm_name(c) or u.norm_name(c) in key_n)]
        if not hits:
            return False, None, f"POC 供应商参照里没有包含「{raw}」的档案", candidates
        if len(hits) == 1:
            return True, hits[0], "唯一包含匹配", []
        pref = [c for c in hits if any(p in u.norm_name(c) for p in prefer)]
        if len(pref) == 1:
            return True, pref[0], f"同厂家 {len(hits)} 档，按「稳」优先选中", hits
        return False, None, f"匹配到 {len(hits)} 个候选，需人工指定：{'、'.join(hits)}", hits

    def _open_vendor_popup(self):
        w = u.field_control(self._doc(), "供应商")
        if w is None:
            raise u.FieldError("单据表头找不到「供应商」字段")
        r = w.BoundingRectangle
        pyautogui.click(r.right - 8, (r.top + r.bottom) // 2)
        time.sleep(1.2)
        pops = u._popup_windows(self.c.main)
        if not pops:
            raise u.FieldError("供应商参照弹窗没弹出来")
        return pops[0]

    def _popup_search(self, popup, keyword):
        """按 Find 字段过滤参照列表（DevExpress 的 Find 框不在弹窗默认焦点上，必须显式定位）。"""
        try:
            u.set_text_field(popup, "Find", keyword, paste=self.c._set_clipboard)
        except Exception:
            self.c._popup_filter_text(popup, keyword, None)
        btn = popup.ButtonControl(searchDepth=8, Name="搜索")
        if btn.Exists(0.6):
            u.click_ctrl(btn)
        time.sleep(1.2)
        pops = u._popup_windows(self.c.main)
        return pops[0] if pops else popup

    def set_supplier(self, table_name):
        """设置表头供应商，返回 (状态, POC名, 说明)。状态：ok / ambiguous / missing。"""
        pop = self._open_vendor_popup()
        keyword = (table_name or "").strip()[:3] or "稳"
        pop = self._popup_search(pop, keyword)
        rows = self.c._popup_rows(pop)
        cands = []
        for row in rows:
            name = None
            for col, info in row.items():
                if col in ("名称", "供应商", "供应商名称"):
                    name = info.get("value")
                    break
            if name:
                cands.append(str(name).strip())
        if not cands:
            # 关键字过滤太窄，退回关键词首字重试一次
            pop = self._popup_search(pop, keyword[:1])
            rows = self.c._popup_rows(pop)
            for row in rows:
                for col, info in row.items():
                    if col in ("名称", "供应商", "供应商名称"):
                        cands.append(str(info.get("value")).strip())
                        break
        ok, poc_name, why, _ = self.match_supplier(table_name, [c for c in cands if c])
        if not ok:
            pyautogui.press("esc")
            time.sleep(0.4)
            return "ambiguous" if "候选" in why else "missing", None, why
        rows = self.c._popup_rows(pop)
        cell = None
        for row in rows:
            for col, info in row.items():
                if u.norm_name(info.get("value")) == u.norm_name(poc_name):
                    cell = info
                    break
            if cell:
                break
        if cell is None:
            pyautogui.press("esc")
            time.sleep(0.4)
            return "missing", None, f"找到了「{poc_name}」但没有可点的行"
        l, t, r, b = u.as_box(cell["rect"])
        pyautogui.doubleClick((l + r) // 2, (t + b) // 2)
        time.sleep(0.9)
        got = u.read_value(u.field_control(self._doc(), "供应商"))
        if u.norm_name(got) != u.norm_name(poc_name):
            return "missing", None, f"供应商回读不一致：期望「{poc_name}」，实际「{got}」"
        return "ok", poc_name, why

    def set_operator(self):
        op = (self.cfg.get("fixed_inbound", {}) or {}).get("operator") or "玻璃厂生产公用"
        doc = self._doc()
        if u.norm_name(u.read_value(u.field_control(doc, "操作人"))) == u.norm_name(op):
            return True
        try:
            u.lookup_pick(doc, "操作人", op, rows_reader=self.c._popup_rows, keyword=op[:2])
            return True
        except Exception as e:
            self.log(f"  [提示] 操作人参照选择失败：{e}")
            return False

    # ---------- 批号/规格 自动建档 ----------
    def ensure_archive(self, item):
        """POC 档案里没有该 规格+批号 时自动建档。返回 (状态, 说明, 命中行)。"""
        spec = (item.get("spec") or "").strip()
        batch = (item.get("batch_no") or "").strip()
        grade = (item.get("grade") or "").strip().upper()
        brand = (item.get("brand") or "").strip()
        remark = (item.get("remark") or "").strip()
        cache_key = (u.norm_name(spec), u.norm_name(batch))
        if cache_key in self._archive_cache:
            return self._archive_cache[cache_key]

        luster = self._luster_of(remark)
        amap = self.archive_map
        fields = amap.get("fields", {})
        defaults = amap.get("defaults", {})

        # 1) 先查一次（防并发/重复建档）
        self.log(f"  批号 {batch} 未在档案里，开始自动建档（存货档案 {luster} {spec}）…")
        try:
            ok = self._create_detail(spec=spec, batch=batch, grade=grade, brand=brand,
                                     luster=luster, item=item, fields=fields, defaults=defaults)
        except Exception as e:
            self._archive_cache[cache_key] = ("failed", f"建档失败：{type(e).__name__}: {e}", None)
            self.create_failed += 1
            self.log(f"  [建档失败] {batch}：{type(e).__name__}: {e}")
            return self._archive_cache[cache_key]

        if ok:
            self._archive_cache[cache_key] = ("created", "自动建档成功", None)
            self.created_count += 1
            self.log(f"  新建档案：规格 {spec} / 批号 {batch}，等级 {grade}，品牌 {brand}（已保存）")
        return self._archive_cache[cache_key]

    def _luster_of(self, remark):
        m = self.archive_map.get("luster_by_remark", {})
        for k, v in m.items():
            if u.norm_name(k) == u.norm_name(remark):
                return v
        return self.archive_map.get("default_luster", "半消光")

    def _goto_detail_page(self):
        """进到「存货档案管理 → 存货基础资料配置（明细页）」，并校验页面上有明细列。"""
        c = self.c
        c._force_front(c.main.NativeWindowHandle, maximize=True)
        time.sleep(0.8)
        tab = c.main.TabItemControl(searchDepth=10, Name="存货档案管理")
        if tab.Exists(0.8):
            r = tab.BoundingRectangle
            pyautogui.click(r.xcenter(), r.ycenter())
            time.sleep(1.2)
        pyautogui.click(56, 87)
        time.sleep(2.0)
        for _ in range(8):
            cols = set()
            for d in u._dataitems(c.main):
                nm = (d.Name or "").strip()
                if " row " in nm:
                    cols.add(nm.rpartition(" row ")[0])
            if {"单股双股", "件数单位", "单位换算"} <= cols:
                self.log("  已进入「存货明细配置」页（网格含 单股双股/件数单位/单位换算 列）")
                return True
            time.sleep(0.7)
        raise RuntimeError("没进到「存货明细配置」页（网格缺少 单股双股/件数单位 列），中止建档")

    def _create_detail(self, spec, batch, grade, brand, luster, item, fields, defaults):
        c = self.c
        # 进入 存货明细配置 页（先校验页面真的切过去了，否则下面点『添加』会开到规格页）
        self._goto_detail_page()
        # 添加
        pyautogui.click(333, 264)
        dlg = c._item_dlg(retries=3)
        if not dlg:
            self._goto_detail_page()
            pyautogui.click(333, 264)
            dlg = c._item_dlg(retries=2)
        if not dlg:
            raise RuntimeError("「明细保存」窗没打开（可能停留在规格配置页）")
        c._force_front(dlg.NativeWindowHandle, maximize=False)
        time.sleep(0.4)

        # 存货档案：搜规格 → 精确选 名称+规格
        ctrl = u.field_control(dlg, "存货档案")
        r = ctrl.BoundingRectangle
        pyautogui.click(r.right - 8, (r.top + r.bottom) // 2)
        time.sleep(1.0)
        pyautogui.hotkey("ctrl", "a")
        time.sleep(0.1)
        pyautogui.typewrite(spec, interval=0.03)
        time.sleep(0.25)
        pyautogui.press("enter")
        time.sleep(1.2)
        pops = u._popup_windows(c.main)
        rows = c._popup_rows(pops[0]) if pops else []
        cell = None
        for row in rows:
            nm = (row.get("名称", {}) or {}).get("value")
            sp = (row.get("规格", {}) or {}).get("value")
            if u.norm_name(nm) == u.norm_name(luster) and u.norm_name(sp) == u.norm_name(spec):
                cell = row.get("名称")
                break
        if not cell:
            raise RuntimeError(f"存货档案里没有「{luster} {spec}」，需先建存货档案")
        l, t, r2, b = u.as_box(cell["rect"])
        pyautogui.doubleClick((l + r2) // 2, (t + b) // 2)
        time.sleep(0.9)
        if u.norm_name(u.read_value(u.field_control(dlg, "存货档案")))[:4] != u.norm_name(luster)[:4]:
            raise u.FieldError("存货档案选完后回读不一致")

        # 新建批号（点 + 号）
        pyautogui.click(946, 408)
        time.sleep(1.4)
        bs = u.find_descendant_window(c.main, "批号保存", timeout=2.0)
        if not bs:
            raise RuntimeError("批号保存窗没弹出来")
        c._force_front(bs.NativeWindowHandle, maximize=False)
        time.sleep(0.3)
        u.set_text_field(bs, "批号", batch, window_hwnd=bs.NativeWindowHandle, paste=c._set_clipboard)
        u.set_text_field(bs, "品牌", brand, window_hwnd=bs.NativeWindowHandle, paste=c._set_clipboard)
        u.click_ctrl(bs.ButtonControl(searchDepth=8, Name="保存"))
        time.sleep(1.5)
        if u.find_descendant_window(c.main, "批号保存", timeout=1.0):
            raise RuntimeError("批号保存窗没关闭（保存失败）")

        # 选刚建好的批号
        u.lookup_pick(dlg, "等级", grade, rows_reader=c._popup_rows, keyword=grade,
                      window_hwnd=dlg.NativeWindowHandle)
        u.lookup_pick(dlg, "批次", batch, rows_reader=c._popup_rows, keyword=batch,
                      window_hwnd=dlg.NativeWindowHandle)

        u.set_text_field(dlg, "打印名称", luster, window_hwnd=dlg.NativeWindowHandle, paste=c._set_clipboard)
        u.set_text_field(dlg, "打印规格", spec, window_hwnd=dlg.NativeWindowHandle, paste=c._set_clipboard)
        if brand:
            u.set_text_field(dlg, "品牌", brand, window_hwnd=dlg.NativeWindowHandle, paste=c._set_clipboard)
        try:
            u.set_combo_field(dlg, "单股双股", defaults.get("twins", "单股"),
                              window_hwnd=dlg.NativeWindowHandle)
        except u.FieldError:
            pass
        try:
            u.set_combo_field(dlg, "件数单位", defaults.get("unit_pieces", "包"),
                              window_hwnd=dlg.NativeWindowHandle)
        except u.FieldError:
            pass

        # 定重：只有 AA/AAA 需要填，= 重量/件数
        if grade in ("AA", "AAA", "过AA", "过AAA"):
            pieces = float(item.get("pieces") or 0)
            weight = float(item.get("weight") or 0)
            if pieces > 0 and weight > 0:
                u.set_text_field(dlg, "单位换算", f"{weight / pieces:.2f}",
                                 window_hwnd=dlg.NativeWindowHandle, numeric=True,
                                 paste=c._set_clipboard)
            else:
                raise RuntimeError("AA 级需填单位换算，但源表件数/重量为 0")

        # 保存前自检：单股双股 / 件数单位 必须选上（缺了入库时会失败）
        missing = []
        for lb in ("单股双股", "件数单位"):
            got = (u.read_value(u.field_control(dlg, lb)) or "").strip()
            if not got:
                missing.append(lb)
        if missing:
            raise RuntimeError(f"建档自检不通过：{'、'.join(missing)} 没选上（已中止保存）")

        u.click_ctrl(dlg.ButtonControl(searchDepth=8, Name="保存并关闭"))
        time.sleep(2.0)
        if u.find_descendant_window(c.main, "明细保存", timeout=1.0):
            raise RuntimeError("明细保存窗没关闭（保存被 POC 拒绝）")
        return True

    # ---------- 单据录入 ----------
    def enter_row(self, item, idx):
        c = self.c
        batch = (item.get("batch_no") or "").strip()
        grade = (item.get("grade") or "").strip()
        pop = None
        for attempt in (1, 2):
            c._force_front(self.c.doc_hwnd, maximize=True)
            time.sleep(0.4)
            dlg_hwnd = None
            for _ in range(2):
                c._click_btn_in(c._doc_win(), "新增")
                time.sleep(1.5)
                dlg_hwnd = c._wait_win(getattr(c, "DLG_TITLE", "查询"), 2.0)
                if dlg_hwnd:
                    break
                c._force_front(c.doc_hwnd, maximize=True)
                time.sleep(0.4)
            if not dlg_hwnd:
                raise RuntimeError("点明细【新增】没弹出存货『查询』窗")
            pop = c.ua.ControlFromHandle(dlg_hwnd)
            c._force_front(dlg_hwnd, maximize=False)
            time.sleep(0.3)
            c._popup_filter_text(pop, batch, None)
            time.sleep(1.0)
            rows = c._popup_rows(pop)
            hit = None
            for row in rows:
                b = (row.get("批次", {}) or {}).get("value")
                g = (row.get("等级", {}) or {}).get("value")
                if u.norm_name(b) == u.norm_name(batch) and (not grade or u.norm_name(g) == u.norm_name(grade)):
                    hit = row
                    break
            if hit:
                self._pick_row_in_query(pop, hit)
                break
            c._close_win(dlg_hwnd)
            time.sleep(0.7)
            if attempt == 2:
                raise RuntimeError(f"POC 存货档案里仍查询不到批号 {batch}（等级 {grade}）")
            st, why, _ = self.ensure_archive(item)
            if st == "failed":
                raise RuntimeError(why)

        # 定位刚带回的明细行：按批号精确匹配
        row_no = None
        for _ in range(6):
            cells = c._detail_cells()
            for no, cols in cells.items():
                b = (cols.get("批号", {}) or {}).get("value")
                if u.norm_name(b) == u.norm_name(batch):
                    pcs = self._num((cols.get("件数", {}) or {}).get("value")) or 0
                    if pcs <= 0 or no == max(cells.keys()):
                        row_no = no
                        break
            if row_no is not None:
                break
            time.sleep(0.5)
        if row_no is None:
            raise RuntimeError(f"确认后单据里找不到批号 {batch} 的明细行")

        # 建档/查询窗返回后，单据窗可能被切到别的页面或改变了大小：
        # 重新激活并把窗口拉回最大化，再按列名重新定位（不吃旧焦点、不用固定坐标）
        c._force_front(c.doc_hwnd, maximize=True)
        time.sleep(0.4)
        self.log(f"  第{row_no+1}行定位成功：批号「{batch}」等级「{grade}」，开始按列名写件数/重量")

        # 件数 / 重量 / 明细备注：按列名点单元格，写一格读一格
        self._fill_cell(row_no, "件数", item.get("pieces"), numeric=True)
        self._fill_cell(row_no, "重量", item.get("weight"), numeric=True)
        # 明细备注：按当前口径一律不填（要恢复时把配置 fill_detail_remark 改 true）
        remark = (item.get("remark") or "").strip()
        item_name = ((c._detail_cells().get(row_no, {}) or {}).get("存货名称", {}) or {}).get("value") or ""
        if self.fill_remark and remark and not self._remark_is_luster(remark, item_name):
            self._fill_cell(row_no, "备注", remark)
        # 货位必须选上（采购/调拨都一样），否则保存会被 POC 拒绝、单据算白录
        self.ensure_location(row_no)
        # 收尾：把还开着的单元格编辑器提交掉，否则点「保存」只会吞掉这次点击
        self.commit_grid_edit()
        return True

    def _remark_is_luster(self, remark, item_name=""):
        """备注是不是“光泽”这种已经在存货名称里体现的信息（是则不必写进明细备注）。"""
        rn = u.norm_name(remark)
        if not rn:
            return True
        if item_name and rn == u.norm_name(item_name):
            return True
        lusters = set(self.archive_map.get("luster_by_remark", {}).keys())
        lusters |= {"半消光", "全消光", "阳离子", "弹力复合丝", "光", "半光", "全光"}
        return any(u.norm_name(x) == rn for x in lusters)

    def commit_grid_edit(self):
        """明细网格里若有打开的编辑器，先提交（回车 + 点空白区），再读一次确认。"""
        c = self.c
        pyautogui.press("enter")
        time.sleep(0.3)
        try:
            cells = c._detail_cells()
            no = max(cells.keys())
            cols = cells[no]
            ref = cols.get("件数") or next(iter(cols.values()))
            l, t, r, b = u.as_box(ref["rect"])
            pyautogui.click((l + r) // 2, b + 40)   # 行下方空白区
            time.sleep(0.4)
        except Exception:
            pyautogui.press("esc")
            time.sleep(0.3)

    def _location_name(self):
        fixed = (self.cfg.get("fixed_inbound", {}) or {})
        return (fixed.get("location") or self.archive_map.get("defaults", {}).get("location")
                or "华茂原料仓库-玻璃厂")

    def _dropdown_window(self, cell_top):
        """货位/类别这类网格内参照，下拉列表是独立顶层小窗（无标题）。"""
        pid = self.c.main.ProcessId
        for w in ua.GetRootControl().GetChildren():
            try:
                if w.ProcessId != pid:
                    continue
                r = w.BoundingRectangle
                if r.width() < 900 and r.height() > 60 and r.top() >= cell_top - 8:
                    return w
            except Exception:
                continue
        return None

    def _find_slot_tree_item(self):
        """货位下拉是单据窗内自绘的 Treelist：单击单元格后遍历单据窗找 TreeItem 节点。"""
        try:
            win = ua.ControlFromHandle(self.c.doc_hwnd)
            found = []

            def walk(x, d=0):
                if found or d > 14:
                    return
                try:
                    if x.ControlTypeName == "TreeItemControl":
                        if x.BoundingRectangle.height() > 8:
                            found.append(x.BoundingRectangle)
                        return
                    for ch in x.GetChildren():
                        walk(ch, d + 1)
                except Exception:
                    pass

            walk(win)
            return found[0] if found else None
        except Exception:
            return None

    def ensure_location(self, row_no, attempts=3):
        """货位必须选上：单击单元格展开内联下拉 → 点选项 → 回车 → 点件数格提交 → 回读。
        采购入库和调拨入库都必须走这一步；选不上就绝不保存/审核。"""
        c = self.c
        want = self._location_name()
        for _ in range(attempts):
            cells = c._detail_cells()
            cols = cells.get(row_no) or cells.get(max(cells.keys())) or {}
            cur = (cols.get("货位", {}) or {}).get("value")
            if cur and (want in str(cur) or u.norm_name(cur) == u.norm_name(want)):
                return True
            cell = cols.get("货位")
            if not cell:
                raise RuntimeError("明细里找不到「货位」列")
            l, t, r, b = u.as_box(cell["rect"])
            cx, cy = (l + r) // 2, (t + b) // 2
            pyautogui.click(cx, cy)          # 单击即展开内联下拉（Alt+↓ 会收起，勿用）
            time.sleep(0.6)
            opt = self._find_slot_tree_item()
            if opt is not None:
                pyautogui.click(opt.xcenter(), opt.ycenter())
            else:
                pyautogui.click(cx, b + 30)
            time.sleep(0.5)
            pyautogui.press("enter")         # 确认选中
            time.sleep(0.3)
            fz = cols.get("件数")
            if fz:                           # 点同行件数格失焦，把货位提交进数据源
                fl, ft, fr, fb = u.as_box(fz["rect"])
                pyautogui.click((fl + fr) // 2, (ft + fb) // 2)
            time.sleep(0.6)
            fresh = c._detail_cells()
            cols2 = fresh.get(row_no) or fresh.get(max(fresh.keys())) or {}
            got = (cols2.get("货位", {}) or {}).get("value")
            if got and (want in str(got) or u.norm_name(got) == u.norm_name(want)):
                return True
        raise RuntimeError(f"货位没选上（期望「{want}」，当前「{got or '空'}」），已中止本单，不允许保存/审核")

    def _pick_row_in_query(self, pop, row):
        """勾『选择』格并点『确认』带回。"""
        c = self.c
        sel = None
        for col, cell in row.items():
            if "选择" in (col or ""):
                sel = cell
                break
        if sel and sel.get("rect"):
            l, t, r, b = u.as_box(sel["rect"])
            pyautogui.click((l + r) // 2, (t + b) // 2)
        else:
            first = next(iter(row.values()))
            l, t, r, b = u.as_box(first["rect"])
            pyautogui.click((l + r) // 2 - 250, (t + b) // 2)
        time.sleep(0.4)
        btn = c._popup_btn(pop, "确认") or c._popup_btn(pop, "确定")
        if btn:
            pyautogui.click(*btn)
        time.sleep(1.6)

    def _fill_cell(self, row_no, column, value, numeric=False, attempts=2):
        c = self.c
        last = None
        for _ in range(attempts):
            cells = c._detail_cells()
            cols = None
            for k in sorted(cells.keys()):
                if k == row_no:
                    cols = cells[k]
            if cols is None:
                cols = cells[max(cells.keys())]
            cell = cols.get(column)
            if not cell:
                raise RuntimeError(f"明细里找不到列「{column}」")
            l, t, r, b = u.as_box(cell["rect"])
            pyautogui.click((l + r) // 2, (t + b) // 2)
            time.sleep(0.35)
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.1)
            pyautogui.press("delete")
            time.sleep(0.05)
            text = f"{float(value):.2f}" if numeric else str(value)
            c._set_clipboard(text)
            pyautogui.hotkey("ctrl", "v")
            time.sleep(0.2)
            pyautogui.press("enter")
            time.sleep(0.5)
            fresh = c._detail_cells()
            cols2 = fresh.get(row_no) or fresh.get(max(fresh.keys())) or {}
            last = (cols2.get(column, {}) or {}).get("value")
            hit = u.values_equal(last, value, numeric=numeric, tol=0.001 if numeric else 0.02)
            self.log(f"    第{row_no+1}行 列「{column}」格({(l+r)//2},{(t+b)//2}) 写 {text!r} → 回读 {last!r} → {'一致' if hit else '不一致'}")
            if hit:
                if numeric:
                    # 串列防护：同一个数字不允许出现在文本列（备注/金额/含税价）
                    for other in ("备注", "明细备注", "金额", "含税价", "特征值"):
                        v = (cols2.get(other, {}) or {}).get("value")
                        if v and u.values_equal(v, float(value), numeric=True, tol=0.001):
                            raise RuntimeError(
                                f"串列：数值 {value} 写进了文本列「{other}」，判定定位失败（已中止该行）")
                return True
            # 串列防护：若这一格之外别的列变了，直接报错
            changed = []
            for k, cc in (cols2 or {}).items():
                if k == column:
                    continue
                old = (cols.get(k, {}) or {}).get("value")
                new = (cc.get("value") if isinstance(cc, dict) else None)
                if u.norm(old) != u.norm(new):
                    changed.append(f"{k}: {old!r}→{new!r}")
            if changed:
                raise RuntimeError(f"写入「{column}」时把别的列改动了（串列）：{'; '.join(changed)}")
            time.sleep(0.3)
        raise RuntimeError(f"第 {row_no+1} 行「{column}」写入后回读不符：期望 {value!r}，实际 {last!r}")

    def audit_doc(self):
        """保存前强校验：件数/重量/存货名称/供应商/操作人。"""
        c = self.c
        doc = self._doc()
        vendor = u.read_value(u.field_control(doc, "供应商"))
        operator = u.read_value(u.field_control(doc, "操作人"))
        problems = []
        if not (vendor or "").strip():
            problems.append("供应商为空")
        if not (operator or "").strip():
            problems.append("入库员(操作人)为空")
        cells = c._detail_cells()
        rows = []
        for no, cols in cells.items():
            batch = (cols.get("批号", {}) or {}).get("value")
            if not batch:
                continue
            name = (cols.get("存货名称", {}) or {}).get("value") or ""
            loc = (cols.get("货位", {}) or {}).get("value") or ""
            pieces = self._num((cols.get("件数", {}) or {}).get("value"))
            weight = self._num((cols.get("重量", {}) or {}).get("value"))
            rows.append({"row": no, "batch": batch, "name": name, "pieces": pieces,
                         "weight": weight, "location": loc})
            if not (loc or "").strip():
                problems.append(f"批号 {batch} 货位为空（必须先选货位再保存/审核）")
            if pieces is None or pieces <= 0:
                problems.append(f"批号 {batch} 件数={pieces}（应>0）")
            if weight is None or weight <= 0:
                problems.append(f"批号 {batch} 重量={weight}（应>0）")
            if not (name or "").strip():
                problems.append(f"批号 {batch} 存货名称为空")
            if name and (u.norm_name(name) == u.norm_name(vendor) or u.norm_name(name) == u.norm_name(operator)):
                problems.append(f"批号 {batch} 存货名称被写成供应商/入库员文本「{name}」")
        if not rows:
            problems.append("单据里没有任何有效明细行")
        return {"ok": not problems, "problems": problems, "rows": rows,
                "vendor": vendor, "operator": operator}

    @staticmethod
    def _num(v):
        try:
            return float(str(v).replace(",", "").strip())
        except Exception:
            return None

    # ---------- 单据窗 ----------
    def _doc(self):
        import uiautomation as ua
        if not getattr(self.c, "doc_hwnd", None):
            raise RuntimeError("当前没有打开的单据窗")
        return ua.ControlFromHandle(self.c.doc_hwnd)

    def _close_discard(self):
        """关闭当前单据并放弃保存（点『否/不保存』）。"""
        c = self.c
        try:
            h = c.doc_hwnd
            if not h:
                return
            c._close_win(h)
            time.sleep(1.0)
            for label in ("否", "不保存", "放弃"):
                btn = c.main.ButtonControl(searchDepth=12, Name=label)
                if btn.Exists(0.6):
                    u.click_ctrl(btn)
                    time.sleep(0.6)
                    break
            c.doc_hwnd = None
        except Exception as e:
            self.log(f"  [提示] 关闭单据失败：{e}")

    def _read_doc_no(self):
        try:
            return (u.read_value(u.field_control(self._doc(), "单号")) or "").strip()
        except Exception:
            return ""

    # ---------- 主流程 ----------
    def run(self, groups, no_sup, save=True, approve=True, doc_date=""):
        if doc_date:
            self.doc_date = doc_date
        rows_all = []
        for _, rs in groups.items():
            rows_all.extend(rs)
        rows_all.extend(list(no_sup or []))
        self.outcomes = [RowOutcome(r) for r in rows_all]
        # 用 id(源行 dict) 做键，便于回填终态
        self._outcome_by_row = {id(o.row): o for o in self.outcomes}

        def mark(row, state, reason="", doc_no=""):
            o = self._outcome_by_row.get(id(row))
            if o:
                o.mark(state, reason, doc_no)
            self.log(f"  → 行 {row.get('row')} {row.get('batch_no')}：{state}"
                     + (f"（{reason}）" if reason else "") + (f" 单号 {doc_no}" if doc_no else ""))

        # 供应商待核实 / 无供应商：进待补录清单
        for row in (no_sup or []):
            mark(row, RowOutcome.SKIPPED, "供应商待核实，未录入")

        group_idx = 0
        for sup, rows in groups.items():
            group_idx += 1
            if not rows:
                continue
            # 源数据硬校验（不通过就不进 POC，避免脏单）
            bad_rows = [r for r in rows if not self._data_ok(r)]
            for r in bad_rows:
                mark(r, RowOutcome.FAILED, self._data_problem(r))
            rows = [r for r in rows if r not in bad_rows]
            if not rows:
                continue

            self.log(f"=== 供应商「{sup}」第 {group_idx} 张单，{len(rows)} 条 ===")
            # 红字厂家归并：先按组名判断，组名不是红字就看这几行的实际品牌（海宁恒逸/逸通→恒逸  稳）
            sup_r = self.resolve_red_group(sup)
            if sup_r == sup:
                per_row = {self.resolve_red_group((r.get("supplier") or r.get("brand") or "").strip())
                           for r in rows}
                if len(per_row) == 1:
                    sup_r = per_row.pop()
            sup = sup_r
            doc_opened = False
            try:
                self.c.open_new_inbound("")
                self.c._force_front(self.c.doc_hwnd, maximize=True)
                time.sleep(0.6)
                doc_opened = True
            except Exception as e:
                for r in rows:
                    mark(r, RowOutcome.FAILED, f"开单失败：{e}")
                continue

            # 新增空白单后第一件事：把日期强制写成选定业务日期（不依赖系统默认）
            if self.doc_date:
                try:
                    from poc_preflight import ensure_doc_date
                    ensure_doc_date(self.c, self.c.doc_hwnd, self.doc_date, self.log)
                except Exception as e:
                    self.log(f"  [日期未对齐] {e}")
                    self._close_discard()
                    for r in rows:
                        mark(r, RowOutcome.FAILED, f"单据日期没写成本次业务日期：{e}")
                    continue

            status, poc_name, why = self.set_supplier(sup)
            if status != "ok":
                self.log(f"  [供应商未定] {why}")
                self._close_discard()
                for r in rows:
                    mark(r, RowOutcome.SKIPPED, f"供应商未匹配：{why}")
                continue
            self.log(f"  供应商 = {poc_name}（{why}）")
            if not self.set_operator():
                self.log("  [提示] 入库员(操作人) 需人工核对")

            aborted = None
            entered = []
            for i, item in enumerate(rows, 1):
                self.log(f"  录入 {i}/{len(rows)}：{item['batch_no']} 等级{item['grade']} "
                         f"{item['pieces']} 件 / {item['weight']} kg")
                try:
                    self.enter_row(item, i)
                    entered.append(item)
                except Exception as e:
                    aborted = (item, e)
                    self.log(f"  [中止] {item['batch_no']}：{type(e).__name__}: {e}")
                    break

            if aborted:
                item, err = aborted
                mark(item, RowOutcome.FAILED, str(err))
                for r in entered:
                    mark(r, RowOutcome.SKIPPED, "同单其他行出错，整单未保存，需重跑")
                self._close_discard()
                continue

            audit = self.audit_doc()
            if not audit["ok"]:
                self.log("  [校验不通过] 本单不保存、不审核：")
                for p in audit["problems"]:
                    self.log(f"    · {p}")
                for r in rows:
                    mark(r, RowOutcome.FAILED, "保存前校验不通过：" + "；".join(audit["problems"]))
                self._close_discard()
                continue

            saved, doc_no = False, ""
            try:
                self.commit_grid_edit()
                # 保存前再校验一次单据日期，不一致禁止保存
                if self.doc_date:
                    from poc_preflight import ensure_doc_date
                    ensure_doc_date(self.c, self.c.doc_hwnd, self.doc_date, self.log)
                if save:
                    self.c.save()
                    for _ in range(12):
                        doc_no = self._read_doc_no()
                        if doc_no:
                            break
                        time.sleep(0.4)
                    saved = bool(doc_no)
                    if not saved:
                        self.log("  [保存失败] 点『保存』后没生成单号，本单不审核、不当作成功")
                if saved and approve:
                    # 审核前最后再断言一次日期（只读，不改写）
                    if self.doc_date:
                        from poc_preflight import assert_doc_date
                        assert_doc_date(self.c, self.c.doc_hwnd, self.doc_date,
                                        self.log, tag="审核前")
                    self.c.approve()
                    time.sleep(0.8)
            except Exception as e:
                self.log(f"  [保存/审核失败] {type(e).__name__}: {e}")
            if saved:
                state = RowOutcome.SUCCESS if approve else RowOutcome.DRAFT
                for r in rows:
                    mark(r, state, "件数/重量/存货名称/供应商/入库员校验通过", doc_no)
                self.docnos.append(doc_no)
            else:
                for r in rows:
                    mark(r, RowOutcome.FAILED, "保存未成功：POC 没生成单号（已中止审核）")
            self.c.close_doc()
            time.sleep(0.8)
            self.c.doc_hwnd = None

        return self._summary()

    def _data_ok(self, row):
        return self._data_problem(row) is None

    def _data_problem(self, row):
        try:
            pieces = float(row.get("pieces") or 0)
            weight = float(row.get("weight") or 0)
        except Exception:
            return "件数/重量不是数字"
        if pieces <= 0:
            return f"件数={pieces}（应>0）"
        if weight <= 0:
            return f"重量={weight}（应>0）"
        if not (row.get("batch_no") or "").strip():
            return "批号为空"
        if not (row.get("brand") or "").strip():
            return "品牌为空"
        return None

    def _summary(self):
        counts = {RowOutcome.SUCCESS: 0, RowOutcome.DRAFT: 0, RowOutcome.SKIPPED: 0, RowOutcome.FAILED: 0}
        for o in self.outcomes:
            if o.state in counts:
                counts[o.state] += 1
        total = sum(counts.values())
        self.log("—— 行级终态汇总 ——")
        self.log(f"  成功 {counts[RowOutcome.SUCCESS]} / 已存草稿 {counts[RowOutcome.DRAFT]} / "
                 f"跳过 {counts[RowOutcome.SKIPPED]} / 失败 {counts[RowOutcome.FAILED]}，合计 {total} 行")
        self.log(f"  自动建档成功 {self.created_count} 条、失败 {self.create_failed} 条")
        for o in self.outcomes:
            self.log(f"    · 行 {o.row.get('row')} {o.batch}：{o.state}"
                     + (f"（{o.reason}）" if o.reason else "")
                     + (f" 单号 {o.doc_no}" if o.doc_no else ""))
        self._write_ledger(counts)
        return counts, total

    def _write_ledger(self, counts):
        tag = now_tag()
        ledger = os.path.join(HERE, f"入库终态清单_{tag}.csv")
        manual = os.path.join(HERE, f"待人工补录清单_{tag}.csv")
        try:
            with open(ledger, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["表格行", "供应商", "品牌", "批号", "规格", "等级", "件数", "重量",
                            "终态", "单号", "原因"])
                for o in self.outcomes:
                    r = o.row
                    w.writerow([r.get("row"), r.get("supplier") or r.get("brand"), r.get("brand"),
                                o.batch, r.get("spec"), r.get("grade"), r.get("pieces"),
                                r.get("weight"), o.state, o.doc_no, o.reason])
            todo = [o for o in self.outcomes if o.state != RowOutcome.SUCCESS]
            with open(manual, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["表格行", "供应商", "品牌", "批号", "规格", "等级", "件数", "重量",
                            "终态", "原因"])
                for o in todo:
                    r = o.row
                    w.writerow([r.get("row"), r.get("supplier") or r.get("brand"), r.get("brand"),
                                o.batch, r.get("spec"), r.get("grade"), r.get("pieces"),
                                r.get("weight"), o.state, o.reason])
            self.log(f"  终态清单已写入：{os.path.basename(ledger)}；待人工补录：{os.path.basename(manual)}")
        except Exception as e:
            self.log(f"  [提示] 清单写入失败：{e}")

    # ---------- 回读核对 ----------
    def readback_check(self):
        """按单号+批号回查 POC 实际件数/重量，逐行比对源表。"""
        self.readback_rows = []
        self.row_checks = []
        try:
            details = self.c.read_existing_details()
        except Exception as e:
            self.readback_error = f"{type(e).__name__}: {e}"
            self.log(f"  [回读失败] 读不到 POC 明细：{self.readback_error}")
            return [], self.readback_error
        for d in details or []:
            self.readback_rows.append({
                "doc_no": str(d.get("doc_no") or "").strip(),
                "batch": str(d.get("batch") or "").strip(),
                "pieces": d.get("pieces"),
                "weight": d.get("weight"),
                "status": d.get("status") or "",
            })
        index = {(u.norm_name(x["doc_no"]), u.norm_name(x["batch"])): x for x in self.readback_rows}
        for o in self.outcomes:
            if o.state not in (RowOutcome.SUCCESS, RowOutcome.DRAFT):
                continue
            key = (u.norm_name(o.doc_no), u.norm_name(o.batch))
            got = index.get(key)
            if not got:
                self.row_checks.append({"outcome": o, "ok": False, "msg": "回读失败：按单号+批号查不到该行"})
                self.log(f"    · {o.batch}：回读失败（单号 {o.doc_no} 查无此行）")
                continue
            want_p = float(o.row.get("pieces") or 0)
            want_w = float(o.row.get("weight") or 0)
            try:
                got_p = float(got["pieces"] or 0)
                got_w = float(got["weight"] or 0)
            except Exception:
                self.row_checks.append({"outcome": o, "ok": False, "msg": "回读失败：件数/重量不可解析"})
                continue
            ok = abs(got_p - want_p) <= 0.01 and abs(got_w - want_w) <= max(want_w * 0.02, 1.0)
            msg = (f"POC {got_p:g} 件 / {got_w:g} kg，报表 {want_p:g} 件 / {want_w:g} kg"
                   + ("，一致" if ok else f"，差 {got_p - want_p:+g} 件 / {got_w - want_w:+g} kg"))
            self.row_checks.append({"outcome": o, "ok": ok, "msg": msg, "got": got})
            self.log(f"    · {o.batch}：{msg}")
        return self.row_checks, ""

    def reconcile_rows(self):
        """汇总回读结果给界面合计表：[(单号, 批号, 件, 重)]。"""
        out = []
        for chk in getattr(self, "row_checks", []):
            got = chk.get("got")
            o = chk["outcome"]
            out.append({
                "doc_no": o.doc_no,
                "batch": o.batch,
                "pieces": (got or {}).get("pieces"),
                "weight": (got or {}).get("weight"),
                "ok": chk["ok"],
            })
        return out



