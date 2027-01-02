# -*- coding: utf-8 -*-
"""调拨入库（原料入库-其他）2.0：按控件 AutomationId + 明细列名录入，逐格回读。

与采购入库（poc_inbound_v2.InboundV2）的关键差异，全部按实测控件名定位，不用屏幕坐标：
* 单据窗标题「原料入库-其他」，头部字段：tUser 操作人 / tOutWare 调拨出库仓库 / tWare 仓库(目的仓)
  / tBusType 入库类型(调拨入库) / tRelCode 关联单号 / tRemark 备注；
* 明细新增是 tAdd（不是列表里的「新增」），弹出「查询」模态窗：teFind 输入 + btFind 搜索，
  勾「选择」格后点窗内 tAdd「确认」带回；
* 明细网格列：货位/类别/存货名称/规格/批号/生产日期/等级/品牌/特征值/件数/重量（**没有备注列**）；
* 保存前强校验：操作人 / 调拨出库仓库 / 目的仓 / 货位 非空，件数>0、重量>0、存货名称非空；
* 保存、审核后按单号+批号回查列表，件差/重差必须为 0。
"""
import os
import re
import time

import pyautogui
import uiautomation as ua

import poc_core as core
import poc_ui as u
from poc_inbound_v2 import InboundV2, RowOutcome, AbortTaskError

# 头部控件 AutomationId（1268×733 未最大化窗口实测）
HEAD_IDS = {
    "code": "tCode",
    "ware": "tWare",          # 仓库 = 目的仓（入库仓）
    "user": "tUser",          # 操作人
    "outware": "tOutWare",    # 调拨出库仓库
    "bustype": "tBusType",
    "print": "tPrint",
    "remark": "tRemark",
    "relcode": "tRelCode",
}


class TransferV2(InboundV2):
    """调拨入库写单：一张单一个调拨出库仓库，逐行按列名写件数/重量并回读。"""

    def __init__(self, client, cfg, log):
        super().__init__(client, cfg, log)
        self.head = {}
        self.control_page = "inbound_transfer_doc"

    # ==================== 单据窗 / 控件定位 ====================
    def _by_id(self, aid, timeout=0.4):
        doc = self._doc()
        def _locate():
            ctl = doc.Control(searchDepth=14, AutomationId=aid)
            if ctl.Exists(timeout):
                return ctl
            return None
        key = f"aid:{aid}"
        ctl = self.c.memory_control(self.control_page, key, doc, _locate)
        if ctl is not None:
            return ctl
        return None

    def read_id(self, aid):
        ctl = self._by_id(aid)
        return (u.read_value(ctl) or "").strip() if ctl is not None else ""

    def click_id(self, aid):
        ctl = self._by_id(aid)
        if ctl is None:
            raise RuntimeError(f"单据窗里找不到控件 {aid}")
        # 明细【新增】会弹出模态『查询』窗：不能用 UIA Invoke（会同步阻塞到弹窗关闭，看门狗/线程卡死），
        # 改为鼠标点控件中心（非阻塞），失败再退回 SetFocus+空格。
        try:
            ctl.Click()
        except Exception:
            ctl.SetFocus()
            pyautogui.press("space")
        self._sleep(0.4)
        return ctl

    # ---------- 参照弹窗（操作人 / 调拨出库仓库 / 目的仓）----------
    def _open_ref(self, aid, label):
        ctl = self._by_id(aid)
        if ctl is None:
            raise RuntimeError(f"单据窗里找不到「{label}」控件 {aid}")
        btn = None
        for ch in ctl.GetChildren():
            if ch.ControlTypeName == "ButtonControl":
                btn = ch
                break
        if btn is not None:
            try:
                btn.GetInvokePattern().Invoke()
            except Exception:
                btn.Click()
        else:
            try:
                ctl.Click()
            except Exception:
                ctl.SetFocus()
                pyautogui.press("f4")
        for _ in range(8):
            pops = u._popup_windows(self.c.main)
            if pops:
                self._sleep(0.3)
                return pops[0]
            self._sleep(0.5)
        return None

    def _names_of(self, pop):
        return [str((r.get("名称") or {}).get("value") or "").strip() for r in self.c._popup_rows(pop)]

    def _close_popup(self, pop):
        try:
            for nm in ("取消", "关闭"):
                b = pop.ButtonControl(searchDepth=8, Name=nm)
                if b.Exists(0.3):
                    try:
                        b.GetInvokePattern().Invoke()
                    except Exception:
                        b.Click()
                    self._sleep(0.4)
                    return
            pyautogui.press("escape")
            self._sleep(0.4)
        except Exception:
            pass

    def _popup_alive(self):
        try:
            return bool(u._popup_windows(self.c.main))
        except Exception:
            return False

    def _wait_popup_closed(self, timeout=1.5):
        """轮询等参照浮层关闭（确认带回后弹窗消失）；超时返回 False。"""
        end = time.time() + timeout
        while time.time() < end:
            if not self._popup_alive():
                return True
            self._sleep(0.1)
        return not self._popup_alive()

    def _choose_ref_row(self, pop, matcher, label):
        """在参照弹窗里按 matcher 找名称行，双击单元格中心选中。
        返回 (picked_name, names)；未命中返回 (None, names)。"""
        rows = self.c._popup_rows(pop)
        names = [str((r.get("名称") or {}).get("value") or "").strip() for r in rows]
        self.c.remember_dropdown_options(self.control_page, label, names)
        self.log(f"    [{label}] 参照 {len(names)} 项：{'、'.join(names[:20])}")
        for r0 in rows:
            cell = r0.get("名称") or {}
            nm = str(cell.get("value") or "").strip()
            if not nm:
                continue
            if matcher(nm):
                ctrl = cell.get("control")
                rr = cell.get("rect")
                try:
                    if ctrl is not None:
                        ctrl.SetFocus()
                except Exception:
                    ctrl = None
                if rr and rr[2] > rr[0] and rr[3] > rr[1]:
                    pyautogui.doubleClick((rr[0] + rr[2]) // 2, (rr[1] + rr[3]) // 2)
                elif ctrl is not None:
                    try:
                        ctrl.DoubleClick()
                    except Exception:
                        pyautogui.press("enter")
                else:
                    pyautogui.press("enter")
                return nm, names
        return None, names

    def pick_ref(self, aid, matcher, label, required=True):
        """打开参照 → 按 matcher 双击选中一行 → 等弹窗关闭 → 回读断言；失败重试 2 次。
        返回选中的名称（失败按 required 抛错或返回 ""）。"""
        picked = None
        last_got = ""
        names = []
        for attempt in range(1, 3):
            pop = self._open_ref(aid, label)
            if pop is None:
                if required:
                    raise RuntimeError(f"「{label}」参照弹窗没打开，无法自动填写")
                return ""
            picked, names = self._choose_ref_row(pop, matcher, label)
            if picked is None:
                self._close_popup(pop)
                if required:
                    raise RuntimeError(f"「{label}」参照里没有匹配项（可见：{'、'.join(names[:20])}）")
                return ""
            # 等浮层关闭；未关闭再补一次回车兜底（个别参照行回车才确认）
            self._sleep(0.3)
            if not self._wait_popup_closed(1.5):
                pyautogui.press("enter")
                self._wait_popup_closed(1.0)
            # POC 回填字段可能略慢：轮询等待约 1.8 秒再判失败，避免立刻读空导致整轮参照重选
            last_got = self.read_id(aid)
            if u.norm_name(last_got) != u.norm_name(picked):
                for _ in range(10):
                    self._sleep(0.18)
                    last_got = self.read_id(aid)
                    if u.norm_name(last_got) == u.norm_name(picked):
                        break
            if u.norm_name(last_got) == u.norm_name(picked):
                self.log(f"    [{label}] 选中「{picked}」→ 回读「{last_got}」→ 一致")
                return last_got
            self.log(f"    [{label}] 选中「{picked}」→ 回读「{last_got}」→ 不一致（第 {attempt}/2 次）")
            self._close_popup(pop)
            self._sleep(0.4)
        if required:
            raise RuntimeError(f"「{label}」写入后回读不符：期望 {picked!r}，实际 {last_got!r}")
        return ""

    # ---------- 头部三字段 ----------
    def set_operator(self):
        want = ((self.cfg.get("fixed_inbound") or {}).get("operator")
                or (self.cfg.get("fixed_outbound") or {}).get("operator")
                or "玻璃厂生产公用")
        got = self.pick_ref(HEAD_IDS["user"], lambda n: u.norm_name(n) == u.norm_name(want), "操作人")
        self.head["operator"] = got
        return got

    def set_out_warehouse(self, want):
        if not want:
            raise RuntimeError("备注解析不出调拨来源（三西厂/新厂），本单挂起为「待人工」，不保存")
        suffix = want.split("-")[-1] if "-" in want else want
        got = self.pick_ref(
            HEAD_IDS["outware"],
            lambda n: (u.norm_name(n) == u.norm_name(want))
            or (("原料仓库" in n or "原料" in n) and suffix in n),
            "调拨出库仓库")
        self.head["out_warehouse"] = got
        return got

    def set_target_warehouse(self, remark):
        """目的仓：备注里写了「转入 XXX」就按它；没写就沿用单据默认（玻璃厂）。
        POC 该单据类型只放一个目的仓时，明确记日志，绝不静默改成登录默认仓。"""
        cur = self.read_id(HEAD_IDS["ware"])
        m = re.search(r"转入\s*([^）)】\s、，,。]+)", remark or "")
        want = m.group(1).strip() if m else ""
        if not want:
            self.head["warehouse"] = cur
            self.log(f"    [目的仓] 备注未写「转入 XXX」，沿用单据默认「{cur}」")
            return cur
        if u.norm_name(want) == u.norm_name(cur):
            self.head["warehouse"] = cur
            self.log(f"    [目的仓] 备注解析「{want}」，与当前值一致")
            return cur
        pop = self._open_ref(HEAD_IDS["ware"], "目的仓")
        if pop is None:
            raise RuntimeError("「目的仓」参照弹窗没打开")
        names = self._names_of(pop)
        rows = self.c._popup_rows(pop)
        self.c.remember_dropdown_options(self.control_page, "目的仓", names)
        self.log(f"    [目的仓] 备注解析「{want}」，参照可见：{'、'.join(names[:20])}")
        hit = None
        for r0 in rows:
            nm = str((r0.get("名称") or {}).get("value") or "").strip()
            if u.norm_name(nm) == u.norm_name(want):
                hit = (nm, r0)
                break
        if hit:
            rr = hit[1]["名称"]["rect"]
            pyautogui.doubleClick((rr[0] + rr[2]) // 2, (rr[1] + rr[3]) // 2)
            self._sleep(1.0)
            got = self.read_id(HEAD_IDS["ware"])
            if u.norm_name(got) != u.norm_name(hit[0]):
                raise RuntimeError(f"目的仓写入后回读不符：期望 {hit[0]!r}，实际 {got!r}")
            self.head["warehouse"] = got
            self.log(f"    [目的仓] 已改为「{got}」")
            return got
        self._close_popup(pop)
        if len(names) == 1 and u.norm_name(names[0]) == u.norm_name(cur):
            self.log(f"    [目的仓] POC 该单据类型只允许「{cur}」（参照仅 {len(names)} 项），"
                     f"备注里的「{want}」选不上 → 目的仓保持「{cur}」，来源仓由「调拨出库仓库」承载")
            self.head["warehouse"] = cur
            return cur
        raise RuntimeError(f"目的仓「{want}」在 POC 参照里选不到，本单挂起为「待人工」")

    # ==================== 开单 ====================
    def open_doc(self):
        c = self.c
        c._close_doc_windows()
        c._force_front(c.main.NativeWindowHandle, maximize=True)
        self._sleep(0.4)
        c.navigate_to(c.LIST_NAME)
        child = c._find_mdi_child(c.LIST_NAME)
        if child is None:
            raise RuntimeError(f"未打开『{c.LIST_NAME}』列表页")
        if not c._activate_mdi_child(child):
            raise RuntimeError(f"列表页签『{c.LIST_NAME}』未能切到最前，无法新增调拨单")
        self._sleep(0.25)
        c.doc_hwnd = None
        for _ in range(3):
            c._click_btn_in(c._find_mdi_child(c.LIST_NAME) or child, "新增")
            # 轮询等单据窗出现（替代固定 sleep 2s，窗口一出来就继续）
            c.doc_hwnd = c._wait_win(c.DOC_TITLE, 4.0)
            if c.doc_hwnd:
                break
            c._force_front(c.main.NativeWindowHandle, maximize=True)
            self._sleep(0.4)
        if not c.doc_hwnd:
            raise RuntimeError("点【新增】后没弹出『原料入库-其他』调拨单据窗")
        c._force_front(c.doc_hwnd, maximize=True)
        self._sleep(0.6)
        self.log(f"  已开调拨单据窗：入库类型「{self.read_id('tBusType')}」"
                 f"入库打印「{self.read_id('tPrint')}」")

    # ==================== 明细 ====================
    def _filter_query(self, q, keyword):
        c = self.c
        fe = q.Control(searchDepth=12, AutomationId="teFind")
        if not fe.Exists(1.0):
            raise RuntimeError("查询窗里找不到搜索框 teFind")
        fe.SetFocus()
        self._sleep(0.15)
        pyautogui.hotkey("ctrl", "a")
        pyautogui.press("delete")
        c._set_clipboard(str(keyword))
        pyautogui.hotkey("ctrl", "v")
        self._sleep(0.15)
        bt = q.Control(searchDepth=12, AutomationId="btFind")
        if bt.Exists(0.5):
            try:
                bt.GetInvokePattern().Invoke()
            except Exception:
                bt.Click()
        else:
            pyautogui.press("enter")
        self._sleep(1.2)

    def enter_row(self, item, idx):
        with self._quiet_watchdog(f"写调拨明细 {item.get('batch_no', '')}"):
            return self._enter_row_inner(item, idx)

    def _enter_row_inner(self, item, idx):
        c = self.c
        batch = (item.get("batch_no") or "").strip()
        grade = (item.get("grade") or "").strip()
        self._current_batch = batch
        c._force_front(c.doc_hwnd, maximize=True)
        self._sleep(0.4)

        # 逐行查询批号；只有查询窗查不到时才现场建档（按需建档），建档后重新查询一次
        from poc_inbound_v2 import ArchiveNotReadyError
        dlg = None
        hit = None
        for attempt in (1, 2):
            dlg = None
            for _ in range(2):
                self.click_id("tAdd")
                self._sleep(0.5)
                dlg = u.find_descendant_window(c.main, "查询", timeout=3.0)
                if dlg is not None:
                    break
                c._force_front(c.doc_hwnd, maximize=True)
                self._sleep(0.2)
            if dlg is None:
                raise RuntimeError("点明细【新增】(tAdd) 没弹出存货『查询』窗")

            c._force_front(dlg.NativeWindowHandle, maximize=False)
            self._sleep(0.2)
            self.run_step("筛选调拨查询", lambda: self._filter_query(dlg, batch), attempts=3)
            rows = c._popup_rows(dlg)
            self.log(f"    查询「{batch}」命中 {len(rows)} 行")
            hit = None
            for r0 in rows:
                b = str((r0.get("批次") or {}).get("value") or "").strip()
                g = str((r0.get("等级") or {}).get("value") or "").strip()
                if u.norm_name(b) == u.norm_name(batch) and (not grade or u.norm_name(g) == u.norm_name(grade)):
                    hit = r0
                    break
            if hit is not None:
                break
            try:
                self._close_popup(dlg)
            except Exception:
                pass
            self._sleep(0.7)
            if attempt == 2:
                raise RuntimeError(f"POC 存货档案里仍查询不到批号 {batch}（等级 {grade}）")
            st, why, _ = self.ensure_archive(item)
            if st == "failed":
                raise ArchiveNotReadyError(why)
            self._sleep(0.5)
        if hit is None:
            raise RuntimeError(f"POC 存货档案里查询不到批号 {batch}（等级 {grade}）")

        self.log("    勾选行：" + "、".join(
            f"{k}={v.get('value')}" for k, v in hit.items() if k in ("存货名称", "批次", "规格", "等级", "品牌")))
        sel = None
        for col, cell in hit.items():
            if "选择" in (col or ""):
                sel = cell
                break
        if sel:
            self._click_cell_control(sel, action="toggle")
        else:
            first = next(iter(hit.values()))
            self._click_cell_control(first, action="click")
        self._sleep(0.4)

        ok_btn = dlg.Control(searchDepth=6, AutomationId="tAdd")
        if not ok_btn.Exists(0.5):
            raise RuntimeError("查询窗里找不到『确认』按钮 tAdd")
        try:
            ok_btn.Click()
        except Exception:
            ok_btn.GetInvokePattern().Invoke()
        self._sleep(0.5)

        # 建档/切窗返回后：重新激活单据窗，按列名重新定位（不吃旧焦点）
        c._force_front(c.doc_hwnd, maximize=False)
        self._sleep(0.5)
        row_no = None
        for _ in range(12):
            cells = c._detail_cells()
            for no, cols in cells.items():
                b = (cols.get("批号") or {}).get("value")
                if u.norm_name(b) == u.norm_name(batch):
                    row_no = no
            if row_no is not None:
                break
            self._sleep(0.5)
        if row_no is None:
            raise RuntimeError(f"确认后单据里找不到批号 {batch} 的明细行")
        self.log(f"  第{row_no + 1}行定位成功：批号「{batch}」等级「{grade}」，开始按列名写件数/重量")

        # 复用刚读到的明细单元格，避免再遍历一次整张网格 UIA
        self.verify_auto(row_no, item, cols=cells.get(row_no))
        fixed_missing = core.is_fixed_missing_weight(item)
        self._fill_cell(row_no, "件数", item.get("pieces"), numeric=True)
        if fixed_missing:
            # 调拨明细同为 POC 存货明细网格：AA/AAA 定重行报表漏填重量时只填件数，重量由 POC 自动带出；
            # 带不出来也不中止，继续录入，全部结束后统一提示人工补填。
            aw = self._wait_auto_weight(row_no, batch)
            if aw and aw > 0:
                item["_auto_weight"] = round(aw, 2)
                item["_weight_auto"] = True
                self.log(f"    第{row_no + 1}行 报表重量未填（等级{grade}定重）：只填件数 {item.get('pieces')}，"
                         f"POC 自动带出重量 {aw:.2f} kg → 采用")
            else:
                item["_weight_manual"] = True
                self.manual_weight_batches.append({
                    "row": item.get("row"), "batch": batch, "grade": grade,
                    "pieces": item.get("pieces")})
                self.log(f"    第{row_no + 1}行 报表重量未填（等级{grade}定重），POC 未自动带出重量 → "
                         f"继续录入，记入待人工补填清单")
        else:
            self._fill_cell(row_no, "重量", item.get("weight"), numeric=True)
        # 备注：调拨明细没有备注列，按口径一律不填；单据头备注也不写
        self.ensure_location(row_no)
        self.run_step("提交调拨明细编辑", self.commit_grid_edit, attempts=3)
        self.recheck_numbers(row_no, item)
        return True

    @staticmethod
    def _spec_same(a, b):
        """规格比对：相同字面直接算同；报表手写常漏 dtex 的 d（如 260t/288f 对 POC 260dt/288f），
        仅把「数字+d+t」里的 d 归一后相同才放行，其余字母/孔数不同仍严格判不符。"""
        na, nb = u.norm_name(a), u.norm_name(b)
        if na == nb:
            return True
        la = re.sub(r"(\d)d(t)", r"\1\2", na.lower())
        lb = re.sub(r"(\d)d(t)", r"\1\2", nb.lower())
        return la == lb

    def verify_auto(self, row_no, item, cols=None):
        """选存货后系统自动带出的类别/规格/等级/品牌/存货名称，与报表逐一比对。"""
        if cols is None:
            cols = (self.c._detail_cells().get(row_no) or {})
        problems = []

        def val(col):
            return str((cols.get(col) or {}).get("value") or "").strip()

        name = val("存货名称")
        spec = val("规格")
        grade = val("等级")
        brand = val("品牌")
        alias = (self.cfg.get("brand_alias") or {})
        want_brand = alias.get((item.get("brand") or "").strip(), (item.get("brand") or "").strip())
        self.log(f"    自动带出：存货 {name!r} 规格 {spec!r} 等级 {grade!r} 品牌 {brand!r}")
        if not name:
            problems.append("存货名称为空")
        if item.get("spec") and not self._spec_same(spec, item.get("spec")):
            problems.append(f"规格不一致：报表 {item.get('spec')} / POC {spec}")
        if item.get("grade") and not self.c._grade_eq(item.get("grade"), grade):
            problems.append(f"等级不一致：报表 {item.get('grade')} / POC {grade}")
        if want_brand and not (u.norm_name(want_brand) in u.norm_name(brand)
                               or u.norm_name(brand) in u.norm_name(want_brand)):
            problems.append(f"品牌不一致：报表 {item.get('brand')} / POC {brand}")
        if problems:
            raise RuntimeError("自动带出字段与报表不符（" + "；".join(problems) + "），本行中止")

    def recheck_numbers(self, row_no, item):
        """提交编辑器后再回读一次件数/重量，防止保存时被 POC 重算掉。"""
        cols = (self.c._detail_cells().get(row_no) or {})
        pcs = self._num((cols.get("件数") or {}).get("value"))
        wgt = self._num((cols.get("重量") or {}).get("value"))
        want_p = float(item.get("pieces") or 0)
        want_w = float(item.get("weight") or 0)
        if core.is_fixed_missing_weight(item):
            # 报表漏填重量的 AA/AAA 定重行：只核对件数；POC 自动带出重量>0 采用，未带出也不中止，收尾提示人工补
            ok = (pcs is not None and abs(pcs - want_p) < 0.01)
            if wgt and wgt > 0:
                tail = "POC 自动带出重量，一致"
            else:
                tail = "POC 未自动带出重量，需人工补填（不中止）"
            self.log(f"    [复核] 件数 {pcs} / 重量 {wgt}（报表 {want_p:g} / 重量未填，AA定重）→ {tail}")
            if not ok:
                raise RuntimeError(f"提交后件数不符：POC {pcs}，报表 {want_p}")
            return
        ok = (pcs is not None and abs(pcs - want_p) < 0.01
              and wgt is not None and abs(wgt - want_w) <= max(want_w * 0.001, 0.01))
        self.log(f"    [复核] 件数 {pcs} / 重量 {wgt}（报表 {want_p:g} / {want_w:g}）→ {'一致' if ok else '不一致'}")
        if not ok:
            raise RuntimeError(f"提交后件数/重量被改动：POC {pcs}/{wgt}，报表 {want_p}/{want_w}")

    # ==================== 保存前强校验 ====================
    def audit_doc(self):
        c = self.c
        user = self.read_id(HEAD_IDS["user"])
        out_wh = self.read_id(HEAD_IDS["outware"])
        ware = self.read_id(HEAD_IDS["ware"])
        problems = []
        pending_weight = []
        if not user:
            problems.append("操作人为空")
        if not out_wh:
            problems.append("调拨出库仓库为空")
        if not ware:
            problems.append("目的仓(仓库)为空")
        cells = c._detail_cells()
        rows = []
        for no, cols in cells.items():
            batch = (cols.get("批号") or {}).get("value")
            if not batch:
                continue
            name = str((cols.get("存货名称") or {}).get("value") or "").strip()
            loc = str((cols.get("货位") or {}).get("value") or "").strip()
            grade = str((cols.get("等级") or {}).get("value") or "").strip()
            pieces = self._num((cols.get("件数") or {}).get("value"))
            weight = self._num((cols.get("重量") or {}).get("value"))
            rows.append({"row": no, "batch": batch, "name": name, "pieces": pieces,
                         "weight": weight, "location": loc, "grade": grade})
            if not loc:
                problems.append(f"批号 {batch} 货位为空（必须先选货位再保存/审核）")
            if pieces is None or pieces <= 0:
                problems.append(f"批号 {batch} 件数={pieces}（应>0）")
            if weight is None or weight <= 0:
                if core.is_fixed_weight_grade(grade):
                    pending_weight.append({
                        "row": no, "batch": batch, "grade": grade, "pieces": pieces})
                else:
                    problems.append(f"批号 {batch} 重量={weight}（应>0）")
            if not name:
                problems.append(f"批号 {batch} 存货名称为空")
        if not rows:
            problems.append("单据里没有任何有效明细行")
        self.head.update({"operator": user, "out_warehouse": out_wh, "warehouse": ware})
        return {"ok": not problems, "problems": problems, "rows": rows,
                "operator": user, "out_warehouse": out_wh, "warehouse": ware,
                "pending_weight": pending_weight}

    def _read_doc_no(self):
        return self.read_id(HEAD_IDS["code"])

    # ---------- 回读核对（只读列表，不开详情，避免误触报表设计器）----------
    def readback_check(self):
        self.readback_rows = []
        self.row_checks = []
        self.readback_error = ""
        try:
            self.c.navigate_to(self.c.LIST_NAME)
            self._sleep(1.0)
            child = self.c._find_mdi_child(self.c.LIST_NAME)
            if child is not None:
                self.c._force_front(child.NativeWindowHandle, maximize=False)
                self._sleep(0.4)
            rows = self.c._list_doc_rows()
        except Exception as e:
            self.readback_error = f"{type(e).__name__}: {e}"
            self.log(f"  [回读失败] 读不到调拨入库列表：{self.readback_error}")
            return [], self.readback_error
        for r in rows or []:
            self.readback_rows.append({
                "doc_no": str(r.get("doc_no") or "").strip(),
                "batch": str(r.get("batch") or "").strip(),
                "pieces": r.get("pieces"),
                "weight": r.get("weight"),
                "status": r.get("status") or "",
            })
        index = {(u.norm_name(x["doc_no"]), u.norm_name(x["batch"])): x for x in self.readback_rows}
        for o in self.outcomes:
            if o.state not in (RowOutcome.SUCCESS, RowOutcome.DRAFT):
                continue
            got = index.get((u.norm_name(o.doc_no), u.norm_name(o.batch)))
            if not got:
                self.row_checks.append({"outcome": o, "ok": False, "msg": "回读失败：列表里按单号+批号查不到该行"})
                self.log(f"    · {o.batch}：回读失败（单号 {o.doc_no} 查无此行）")
                continue
            want_p = float(o.row.get("pieces") or 0)
            want_w = float(o.row.get("weight") or 0)
            missing_w = core.is_fixed_missing_weight(o.row)
            try:
                got_p = float(got["pieces"] or 0)
                got_w = float(got["weight"] or 0)
            except Exception:
                self.row_checks.append({"outcome": o, "ok": False, "msg": "回读失败：件数/重量不可解析"})
                continue
            if missing_w:
                ok = abs(got_p - want_p) <= 0.01
                msg = (f"POC {got_p:g} 件 / {got_w:g} kg（AA定重自动带出），报表 {want_p:g} 件 / 重量未填"
                       + ("，一致" if ok else f"，件数差 {got_p - want_p:+g}"))
                if ok and got_w <= 0:
                    msg += "；⚠ POC 未自动带出重量，需人工补填重量"
            else:
                ok = abs(got_p - want_p) <= 0.01 and abs(got_w - want_w) <= max(want_w * 0.02, 1.0)
                msg = (f"POC {got_p:g} 件 / {got_w:g} kg（状态 {got['status']}），报表 {want_p:g} 件 / {want_w:g} kg"
                       + ("，一致" if ok else f"，差 {got_p - want_p:+g} 件 / {got_w - want_w:+g} kg"))
            self.row_checks.append({"outcome": o, "ok": ok, "msg": msg, "got": got})
            self.log(f"    · {o.batch}：{msg}")
        return self.row_checks, ""

    # ==================== 主流程 ====================
    def run(self, rows, save=True, approve=False, doc_date=""):
        if doc_date:
            self.doc_date = doc_date
        try:
            self.c.tuner.set_mode("preview" if self.preview_mode else "normal")
        except Exception:
            pass
        rows_all = list(rows or [])
        self.outcomes = [RowOutcome(r) for r in rows_all]
        self.manual_weight_batches = []
        self.stopped_after_current = False  # 浮窗『本单录完后停止』生效标记
        by_row = {id(o.row): o for o in self.outcomes}
        if self.preview_mode:
            self.log("=== 预演模式（只填不保存）：调拨入库完整开单/写表头/写明细/逐行回读，停在保存前；不保存、不审核、不生成单号 ===")
            save = False
            approve = False

        def mark(row, state, reason="", doc_no=""):
            o = by_row.get(id(row))
            if o:
                o.mark(state, reason, doc_no)
            self.log(f"  → 行 {row.get('row')} {row.get('batch_no')}：{state}"
                     + (f"（{reason}）" if reason else "") + (f" 单号 {doc_no}" if doc_no else ""))

        stop_all = False

        def _check_stop(label, err):
            nonlocal stop_all
            if isinstance(err, AbortTaskError):
                stop_all = True
                return True
            try:
                hit = self._note_group_failure(label, err)
            except AbortTaskError as ae:
                self.log(f"  [止损] {ae}")
                stop_all = True
                return True
            if hit:
                stop_all = True
            return hit

        # 按调拨出库仓库分组：一张单只能一个出库仓
        groups = {}
        for r in rows_all:
            wh = (r.get("warehouse") or "").strip()
            if not wh or r.get("warehouse_pending"):
                mark(r, RowOutcome.SKIPPED, "备注解析不出调拨来源仓（三西厂=抱古 / 新厂=狮子山），待人工")
                continue
            groups.setdefault(wh, []).append(r)

        # 按需建档：不再预先集中扫描整张清单；只有调拨录入时查询窗查不到批号才现场建档
        for wh, grp in groups.items():
            if stop_all:
                break
            # 浮窗『本单录完后停止』：上一张调拨单已完整录完保存 → 不再开下一张；剩余条目保留待续跑
            if self._after_current_hit():
                self._finish_after_current()
                stop_all = True
                break
            self.log(f"=== 调拨入库单：调出仓「{wh}」，{len(grp)} 条 ===")
            try:
                self._rc_next(f"开调拨单 {wh}")
                self._call_quiet("开调拨单", self.open_doc)
                if not getattr(self, "memory_scanned", False):
                    try:
                        self.c.ensure_control_memory(self.control_page, self.c.ua.ControlFromHandle(self.c.doc_hwnd))
                    except Exception as me:
                        self.log(f"  [控件记忆] 单据页扫描跳过：{me}")
                    self.memory_scanned = True
            except Exception as e:
                for r in grp:
                    mark(r, RowOutcome.FAILED, f"开单失败：{e}")
                _check_stop("开调拨单", e)
                if stop_all:
                    break
                continue

            # 新增空白单后第一件事：日期强制写成选定业务日期
            if self.doc_date:
                try:
                    from poc_preflight import ensure_doc_date
                    self._call_quiet("写单据日期", ensure_doc_date,
                                     self.c, self.c.doc_hwnd, self.doc_date, self.log)
                except Exception as e:
                    self.log(f"  [日期未对齐] {e}")
                    self._close_discard()
                    for r in grp:
                        mark(r, RowOutcome.FAILED, f"单据日期没写成本次业务日期：{e}")
                    if _check_stop("单据日期", e):
                        break
                    continue
            try:
                self._call_quiet("写表头", self.set_operator)
                self._call_quiet("写表头", self.set_out_warehouse, wh)
                self._call_quiet("写表头", self.set_target_warehouse, grp[0].get("remark") or "")
                self.log(f"    [关联单号] 可不填，留空（当前值「{self.read_id('tRelCode')}」）")
            except Exception as e:
                self.log(f"  [头部未填全] {e}")
                self._close_discard()
                for r in grp:
                    mark(r, RowOutcome.SKIPPED, f"头部字段未填全，整单挂起：{e}")
                continue

            aborted = None
            entered = []
            for i, item in enumerate(grp, 1):
                self.log(f"  录入 {i}/{len(grp)}：{item.get('batch_no')} 等级{item.get('grade')} "
                         f"{item.get('pieces')} 件 / {item.get('weight')} kg")
                try:
                    # 正常行直接进存货查询窗选中；查不到批号时 enter_row 内部现场建档后重查
                    self._rc_next(f"写明细 {item.get('batch_no')}")
                    self.enter_row(item, i)
                    entered.append(item)
                except Exception as e:
                    from poc_inbound_v2 import ArchiveNotReadyError
                    aborted = (item, e, RowOutcome.ARCHIVE_FAILED if isinstance(e, ArchiveNotReadyError) else RowOutcome.FAILED)
                    self.log(f"  [中止] {item.get('batch_no')}：{type(e).__name__}: {e}")
                    break

            if aborted:
                item, err, fail_state = aborted
                mark(item, fail_state, str(err))
                for r in entered:
                    mark(r, RowOutcome.FAILED, "同单其他行出错，整单未保存，需重跑")
                self._close_discard()
                if fail_state == RowOutcome.ARCHIVE_FAILED:
                    for o in self.outcomes:
                        if o.state is None:
                            mark(o.row, RowOutcome.PAUSED,
                                 f"前序批号 {item.get('batch_no')} 建档失败，已暂停未开单")
                    stop_all = True
                    break
                _check_stop("录入调拨明细", err)
                if stop_all:
                    break
                continue

            audit = self._call_quiet("保存前校验", self.audit_doc)
            self._merge_pending_weight(audit)
            if not audit["ok"]:
                self.log("  [校验不通过] 本单不保存、不审核：")
                for p in audit["problems"]:
                    self.log(f"    · {p}")
                for r in grp:
                    mark(r, RowOutcome.FAILED, "保存前校验不通过：" + "；".join(audit["problems"]))
                self._close_discard()
                if _check_stop("保存前校验", RuntimeError("；".join(audit["problems"]))):
                    break
                continue

            saved, doc_no = False, ""
            try:
                # 每行 enter_row 末尾已提交网格编辑并回读复核；这里不再重复提交，省 1 秒/单
                # 保存前再校验日期（已是目标日期则 ensure_doc_date 只读不写；不一致禁止保存）
                if self.doc_date:
                    from poc_preflight import ensure_doc_date
                    self._call_quiet("写单据日期", ensure_doc_date,
                                     self.c, self.c.doc_hwnd, self.doc_date, self.log)
                if self.preview_mode:
                    audit2 = self._call_quiet("预演回读比对", self.audit_doc)
                    rep = self._finish_preview(grp, audit2, f"调拨入库/调出仓{wh}", mark)
                    if not rep["ok"]:
                        if _check_stop("预演比对", RuntimeError("预演逐行/总计比对不一致")):
                            break
                    continue
                if save:
                    self._rc_next("保存单据")
                    self._call_quiet("保存单据", self.c.save)
                    for _ in range(12):
                        doc_no = self._read_doc_no()
                        if doc_no:
                            break
                        self._sleep(0.4)
                    saved = bool(doc_no)
                    if not saved:
                        self.log("  [保存失败] 点『保存』后没生成单号，本单不审核、不当作成功")
                if saved and approve:
                    if self.doc_date:
                        from poc_preflight import assert_doc_date
                        self._call_quiet("审核前校验", assert_doc_date,
                                         self.c, self.c.doc_hwnd, self.doc_date,
                                         self.log, tag="审核前")
                    self._rc_next("审核单据")
                    self._call_quiet("审核单据", self.c.approve)
                    self._sleep(0.8)
                    status = self.read_id("tBusType")
                    self.log(f"  [审核] 单据 {doc_no} 已点审核（入库类型「{status}」，"
                             f"日期 {self.read_id('tDate')}）")
            except Exception as e:
                self.log(f"  [保存/审核失败] {type(e).__name__}: {e}")
                if _check_stop("保存/审核", e):
                    for r in grp:
                        mark(r, RowOutcome.FAILED, f"保存/审核失败：{type(e).__name__}: {e}")
                    self._close_discard()
                    break

            if saved:
                state = RowOutcome.SUCCESS if approve else RowOutcome.DRAFT
                for r in grp:
                    mark(r, state, "操作人/出库仓/目的仓/货位/件数/重量校验通过", doc_no)
                self.docnos.append(doc_no)
            else:
                for r in grp:
                    mark(r, RowOutcome.FAILED, "保存未成功：POC 没生成单号（已中止审核）")
                if _check_stop("保存单据", RuntimeError("保存未成功：POC 没生成单号")):
                    self._close_discard()
                    break
            self._call_quiet("关闭单据", self.c.close_doc)
            self._sleep(0.8)
            self.c.doc_hwnd = None

        if stop_all:
            if not getattr(self, "stopped_after_current", False):
                for o in self.outcomes:
                    if o.state is None:
                        o.mark(RowOutcome.FAILED, "连续同因失败已止损，剩余任务未执行")
                self.log("  [止损] 本次任务已中止，剩余未执行行已标记失败，请查看截图与日志后重试")
        elif self._after_current_hit():
            # 请求在最后一张调拨单录完后才到达：照样消费掉（删除 stop.flag、保留已完成的全部结果）
            self._finish_after_current()
        return self._summary()
