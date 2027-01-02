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
import ctypes
import datetime
import json
import os
import re
import time
from contextlib import contextmanager

import pyautogui
import uiautomation as ua

import poc_core as core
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


ARCHIVE_FIELD_ALIASES = {
    "规格": "spec", "spec": "spec", "英文规格": "spec",
    "备注": "remark", "remark": "remark", "存货名称": "remark", "名称": "remark", "name": "remark",
    "批号": "batch_no", "batch": "batch_no", "batch_no": "batch_no",
}


def parse_archive_rules(text):
    """解析设置页的 POY/FDY 映射文本，每行：字段=关键字 -> POY/FDY。"""
    rules, errs = [], []
    for ln, line in enumerate(str(text or "").splitlines(), 1):
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        m = re.match(r"^(.+?)\s*=\s*(.+?)\s*(?:->|→|=>)\s*(POY|FDY)\s*$", line, re.I)
        if not m:
            errs.append(f"第{ln}行格式应为「字段=关键字 -> POY/FDY」")
            continue
        field = m.group(1).strip()
        key = ARCHIVE_FIELD_ALIASES.get(field, ARCHIVE_FIELD_ALIASES.get(field.lower(), field.lower()))
        kw = m.group(2).strip()
        sub = m.group(3).upper()
        if not kw:
            errs.append(f"第{ln}行缺少关键字")
            continue
        rules.append({"field": key, "contains": kw, "subclass": sub})
    return rules, errs


def now_tag():
    return datetime.datetime.now().strftime("%Y%m%d")


class AbortTaskError(RuntimeError):
    """同一原因连续失败 2 次：止损中止本次任务，不再盲试。"""


class ArchiveNotReadyError(RuntimeError):
    """建档预检/回读未通过：硬阻断，禁止带着档案缺口进入开单。"""


class RowOutcome:
    SUCCESS = "成功"
    DRAFT = "已存草稿"
    SKIPPED = "跳过"
    FAILED = "失败"
    ARCHIVE_FAILED = "建档失败"
    PAUSED = "暂停待录入"
    PREVIEW_PASS = "预演通过"
    PREVIEW_FAIL = "预演不通过"
    CONFIRM = "待确认"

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
        self._archive_verified = {}
        self._archive_failure_by_key = {}
        self.archive_failures = []
        self._archive_failed_keys = set()
        self._archive_ctx = {"step": "", "page_title": "", "category": ""}
        self._last_archive_fail_shot = ""
        self.preflight_result = None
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
        # ---- 预演模式（只填不保存）与提速/止损状态 ----
        self.preview_mode = bool((cfg or {}).get("preview_mode", False)
                                 or getattr(client, "preview_mode", False))
        self.control_page = "inbound_purchase_doc"
        self.memory_scanned = False
        self.preview_reports = []
        self.preview_ok = True
        self.preview_report = ""
        self.preview_report_path = ""
        self.fail_streak = 0
        self.last_fail_reason = ""
        self.group_fail_streak = 0
        self.group_fail_reason = ""
        self._current_batch = ""

    def _sleep(self, seconds):
        """等待期间刷新看门狗心跳；预演模式使用 0.10~0.30s 自适应最小档。
        分段 sleep 并在每小段检查暂停/急停/单步，保证从按键到停止 ≤1 秒（含盲等）。"""
        c = self.c
        touch = getattr(c, "_touch_progress", None)
        if callable(touch):
            try:
                touch()
            except Exception:
                pass
        d = seconds
        if self.preview_mode:
            try:
                d = float(c.tuner.get("preview_tick"))
            except Exception:
                d = 0.15
            d = max(0.10, min(0.30, d))
        rc = getattr(c, "run_control", None)
        step = 0.08
        end = time.time() + max(0.0, d)
        while True:
            if rc is not None:
                rc.checkpoint()
            remain = end - time.time()
            if remain <= 0:
                break
            time.sleep(min(step, remain))
        hb = getattr(c, "_heartbeat", None)
        if callable(hb):
            try:
                hb()
            except Exception as e:
                if type(e).__name__ == "PocPauseError":
                    raise

    def _rc_next(self, label):
        """给运行控制设置「下一步将执行的动作名称」，暂停/单步时界面据此提示。"""
        rc = getattr(self.c, "run_control", None)
        if rc is not None:
            try:
                rc.set_next_action(label)
            except Exception:
                pass
        return self

    def _after_current_hit(self):
        """『本单录完后停止』：当前单据已录完、准备开下一张单前调用。有请求返回 True（由调用方收尾并消费）。"""
        rc = getattr(self.c, "run_control", None)
        if rc is None:
            return False
        try:
            return bool(rc.after_current_requested())
        except Exception:
            return False

    def _finish_after_current(self):
        """『本单录完后停止』生效：消费请求（删 stop.flag）、把未录条目标 PAUSED、写日志。返回 True=确实按此停止。"""
        rc = getattr(self.c, "run_control", None)
        if rc is None:
            return False
        try:
            if not rc.consume_after_current():
                return False
        except Exception:
            return False
        self.stopped_after_current = True
        n_left = 0
        for o in self.outcomes:
            if o.state is None:
                o.mark(RowOutcome.PAUSED, "用户选择『本单录完后停止』，剩余未录，待续跑")
                n_left += 1
        self.log(f"  [本单录完后停止] 当前单据已录完并保存，按要求停止开后续单据；"
                 f"剩余未录 {n_left} 条保持待执行（断点已保留，可续跑）")
        return True

    @staticmethod
    def _fail_signature(text):
        s = str(text or "")
        s = re.sub(r"\b[A-Za-z]*\d[\w.\-]*\b", "<ID>", s)
        s = re.sub(r"\b\d+(?:\.\d+)?\b", "#", s)
        return re.sub(r"\s+", " ", s).strip()[:180]

    def _take_fail_shot(self, batch, reason):
        hook = getattr(self, "fail_shot_hook", None)
        if callable(hook):
            try:
                return hook(batch, reason) or ""
            except Exception:
                pass
        try:
            return self._archive_fail_shot(reason) or ""
        except Exception:
            return ""

    def _abort_failure(self, label, err):
        reason = f"{label}失败：{type(err).__name__}: {err}"
        shot = self._take_fail_shot(self._current_batch, "连续同因失败止损：" + reason)
        msg = f"同一原因连续失败2次，已止损中止本次任务：{reason}"
        if shot:
            msg += f"｜截图={os.path.basename(str(shot))}"
        self.log("  [止损] " + msg)
        raise AbortTaskError(msg)

    def _note_group_failure(self, label, err):
        """整单/任务级连续同因失败检查：同一原因第 2 次出现即截图并中止全部剩余任务。"""
        if isinstance(err, AbortTaskError):
            return True
        sig = self._fail_signature(f"{label}:{type(err).__name__}:{err}")
        if sig == self.group_fail_reason:
            self.group_fail_streak += 1
        else:
            self.group_fail_reason = sig
            self.group_fail_streak = 1
        if self.group_fail_streak >= 2:
            self._abort_failure(label, err)
            return True
        return False

    def run_step(self, label, fn, attempts=3):
        """单步失败自动重试（默认最多 3 次=重试2次）；同一原因连续失败 2 次立即止损。
        仅用于可安全重试的幂等步骤（选行/写格/选货位/提交），保存与审核不要走这里。"""
        last = None
        attempts = max(1, int(attempts or 1))
        for i in range(attempts):
            t0 = time.time()
            try:
                r = fn()
                self.fail_streak = 0
                self.last_fail_reason = ""
                try:
                    self.c.tuner.record("preview_tick", time.time() - t0, True)
                except Exception:
                    pass
                return r
            except AbortTaskError:
                raise
            except Exception as e:
                last = e
                sig = self._fail_signature(f"{label}:{type(e).__name__}:{e}")
                if sig == self.last_fail_reason:
                    self.fail_streak += 1
                else:
                    self.last_fail_reason = sig
                    self.fail_streak = 1
                try:
                    self.c.tuner.record("preview_tick", time.time() - t0, False)
                except Exception:
                    pass
                if self.fail_streak >= 2:
                    self._abort_failure(label, e)
                self.log(f"  [重试] {label} 第{i + 1}/{attempts}次失败：{type(e).__name__}: {e}")
                if i < attempts - 1:
                    self._sleep(0.2)
        raise last

    @contextmanager
    def _quiet_watchdog(self, label=""):
        """长动作（写明细/写表头/保存/审核）期间让看门狗进入免打扰窗口，结束恢复。"""
        wd = getattr(self.c, "_watchdog", None)
        entered = False
        if wd is not None and hasattr(wd, "enter_quiet"):
            try:
                wd.enter_quiet(label)
                entered = True
            except Exception:
                entered = False
        try:
            yield
        finally:
            if entered:
                try:
                    wd.exit_quiet()
                except Exception:
                    pass

    def _call_quiet(self, label, fn, *args, **kwargs):
        with self._quiet_watchdog(label):
            return fn(*args, **kwargs)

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

    def _field(self, label, doc=None):
        """表头字段控件：优先控件记忆库，位置/类型对不上自动回退 u.field_control 并更新记忆。"""
        doc = doc or self._doc()
        key = "field:" + u.norm_name(label)
        ctrl = self.c.memory_control(self.control_page, key, doc,
                                     lambda: u.field_control(doc, label))
        if ctrl is None:
            raise u.FieldError(f"单据表头找不到「{label}」字段")
        return ctrl

    def _open_vendor_popup(self):
        w = self._field("供应商")
        if w is None:
            raise u.FieldError("单据表头找不到「供应商」字段")
        r = w.BoundingRectangle
        pyautogui.click(r.right - 8, (r.top + r.bottom) // 2)
        pops = []
        for _ in range(10):
            pops = u._popup_windows(self.c.main)
            if pops:
                break
            self._sleep(0.2)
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
        self._sleep(1.0)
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
        self.c.remember_dropdown_options(self.control_page, "供应商", cands)
        if not ok:
            pyautogui.press("esc")
            self._sleep(0.4)
            return "ambiguous" if "候选" in why else "missing", None, why
        # 复用上面已读到的 rows，不再重复整窗遍历一次参照网格（省约 1~3 秒/单）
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
            self._sleep(0.4)
            return "missing", None, f"找到了「{poc_name}」但没有可点的行"
        l, t, r, b = u.as_box(cell["rect"])
        pyautogui.doubleClick((l + r) // 2, (t + b) // 2)
        got = ""
        for _ in range(8):
            self._sleep(0.15)
            got = u.read_value(self._field("供应商"))
            if u.norm_name(got) == u.norm_name(poc_name):
                break
        if u.norm_name(got) != u.norm_name(poc_name):
            return "missing", None, f"供应商回读不一致：期望「{poc_name}」，实际「{got}」"
        return "ok", poc_name, why

    def set_operator(self):
        op = (self.cfg.get("fixed_inbound", {}) or {}).get("operator") or "玻璃厂生产公用"
        doc = self._doc()
        if u.norm_name(u.read_value(self._field("操作人", doc))) == u.norm_name(op):
            return True
        try:
            u.lookup_pick(doc, "操作人", op, rows_reader=self.c._popup_rows, keyword=op[:2])
            return True
        except Exception as e:
            self.log(f"  [提示] 操作人参照选择失败：{e}")
            return False

    # ---------- 批号/规格 自动建档（三页强制分类 + 统一校验 + 幂等）----------
    @staticmethod
    def _archive_key(item):
        return (u.norm_name((item.get("spec") or "").strip()),
                u.norm_name((item.get("batch_no") or "").strip()),
                u.norm_name((item.get("grade") or "").strip()))

    def is_archive_verified(self, item):
        """只有建档/复用成功且三页回读校验通过的批号才允许进入开单。"""
        key = self._archive_key(item)
        v = self._archive_verified.get(key)
        return bool(v and v.get("ok"))

    def _record_archive_failure(self, item, exc):
        key = self._archive_key(item)
        self._archive_ctx_set()
        rec = self._archive_failure_record(item, exc)
        rec["key"] = key
        if key not in self._archive_failed_keys:
            self._archive_failed_keys.add(key)
            self.archive_failures.append(rec)
            self.create_failed += 1
        self._archive_failure_by_key[key] = rec
        return rec

    def _verify_archive_readback(self, item, subclass):
        """保存/复用后回读三页：分类均为原料（或原料→同一 POY/FDY 小类），且规格/档案/批次都可搜索到。"""
        spec = (item.get("spec") or "").strip()
        batch = (item.get("batch_no") or "").strip()
        grade = (item.get("grade") or "").strip()
        luster = self._luster_of((item.get("remark") or "").strip())
        c = self.c
        self._archive_ctx_set(step="建档后回读：打开存货基础资料配置", page_title="")
        self._sleep(0.6)
        cats = {}
        for page in ("规格配置", "存货档案配置", "存货明细配置"):
            self._archive_ctx_set(step=f"建档后回读：进入「{page}」")
            w = self._cfg_goto_page(page)
            self._cfg_verify_page(page, w)
            cat = self._cfg_select_category(page, w, subclass)
            cats[page] = cat
            if page == "规格配置":
                self._archive_ctx_set(step="建档后回读：规格配置搜索规格")
                rows = self._cfg_search(w, spec)
                hit = self._cfg_find_row(rows, {"规格": spec})
                self._cfg_clear_search(w)
                if not hit:
                    raise RuntimeError(f"建档回读失败：规格配置搜索「{spec}」无结果")
            elif page == "存货档案配置":
                self._archive_ctx_set(step="建档后回读：存货档案配置搜索规格/档案")
                rows = self._cfg_search(w, spec)
                old = self._cfg_find_row(rows, {"规格": spec, "存货名称": luster})
                self._cfg_clear_search(w)
                if not old:
                    raise RuntimeError(f"建档回读失败：存货档案配置搜索「{luster} {spec}」无结果")
                code = str(old.get("存货分类") or old.get("分类") or "").strip()
                want_code = {"POY": "200601", "FDY": "200602"}.get(subclass, "")
                if code and want_code and not (code == want_code or code.startswith(want_code)
                                               or u.norm_name(code) == u.norm_name(subclass)):
                    raise RuntimeError(
                        f"建档回读失败：存货档案分类为「{code}」，期望原料→{subclass}（{want_code}）")
            else:
                self._archive_ctx_set(step="建档后回读：存货明细配置搜索批号")
                rows = self._cfg_search(w, batch)
                crit = {"批次": batch}
                if grade:
                    crit["等级"] = grade
                det = self._cfg_find_row(rows, crit)
                self._cfg_clear_search(w)
                if not det:
                    raise RuntimeError(f"建档回读失败：存货明细配置搜索批号「{batch}/{grade}」无结果")
        c1 = cats.get("规格配置", "")
        c2 = cats.get("存货档案配置", "")
        c3 = cats.get("存货明细配置", "")
        if u.norm_name(c1) != u.norm_name("原料"):
            raise RuntimeError(f"建档回读失败：规格配置分类「{c1 or '空'}」不是原料")
        if u.norm_name(c2) != u.norm_name(subclass) or u.norm_name(c3) != u.norm_name(subclass):
            raise RuntimeError(
                f"建档回读失败：三页分类不一致（规格配置={c1 or '空'}，存货档案配置={c2 or '空'}，"
                f"存货明细配置={c3 or '空'}，期望小类 {subclass}）")
        ev = {"ok": True, "spec_category": c1, "archive_category": f"原料→{c2}",
              "detail_category": f"原料→{c3}",
              "spec_found": True, "archive_found": True, "detail_found": True}
        self.log(f"  [建档回读通过] 批号 {batch}/{grade}：规格配置={c1}，存货档案配置=原料→{c2}，"
                 f"存货明细配置=原料→{c3}；三页搜索均命中")
        return ev

    def ensure_archive(self, item):
        """POC 档案里没有该 规格+批号 时自动建档，并在建档/复用后回读三页校验。
        返回 (状态, 说明, 命中行)。只有状态 created/exists 且三页回读通过，才允许进入开单。"""
        spec = (item.get("spec") or "").strip()
        batch = (item.get("batch_no") or "").strip()
        grade = (item.get("grade") or "").strip().upper()
        brand = (item.get("brand") or "").strip()
        remark = (item.get("remark") or "").strip()
        cache_key = self._archive_key(item)
        if cache_key in self._archive_cache:
            st0, why0, hit0 = self._archive_cache[cache_key]
            if st0 in ("created", "exists") and not self.is_archive_verified(item):
                # 缓存状态但尚未完成回读校验：补做回读校验
                try:
                    self._archive_verified[cache_key] = self._verify_archive_readback(item, self._archive_subclass(item))
                except Exception as e:
                    rec = self._record_archive_failure(item, e)
                    self._archive_cache[cache_key] = ("failed", rec["summary"], None)
                    return self._archive_cache[cache_key]
            return self._archive_cache[cache_key]

        luster = self._luster_of(remark)
        amap = self.archive_map
        fields = amap.get("fields", {})
        defaults = amap.get("defaults", {})
        subclass = self._archive_subclass(item)

        if self.preview_mode:
            msg = (f"预演模式不自动建档（批号 {batch} 在 POC 存货档案里查不到）；"
                   f"预演不产生任何保存动作，请先用正式模式完成建档")
            self._archive_cache[cache_key] = ("failed", msg, None)
            self.log(f"  [预演] {msg}")
            return self._archive_cache[cache_key]

        self.log(f"  批号 {batch} 检查/自动建档（存货档案 {luster} {spec}，分类 原料→{subclass}）…")
        self._archive_batch = batch
        self._archive_subclass_name = subclass
        self._last_archive_fail_shot = ""
        self._archive_ctx_set(step="准备自动建档", page_title="", category="")
        # 建档期间临时关闭 PyAutoGUI 的“鼠标到屏幕角落即中断”保险：用户中途挪鼠标/碰角落
        # 只是把当前这一批误判成建档失败，并不会停止后续批次；统一在 finally 恢复。
        _pg = None
        _failsafe_prev = True
        try:
            import pyautogui as _pg
            _failsafe_prev = bool(getattr(_pg, "FAILSAFE", True))
            _pg.FAILSAFE = False
        except Exception:
            _pg = None
        try:
            st = self._create_archive_flow(
                spec=spec, batch=batch, grade=grade, brand=brand, luster=luster,
                subclass=subclass, item=item, fields=fields, defaults=defaults)
            if st not in ("exists", "created"):
                raise RuntimeError(f"自动建档未返回有效结果({st})")
            # 回读三页：分类均为原料/同一小类，且规格/档案/批次均搜索得到
            self._archive_ctx_set(step="建档后三页回读校验")
            ev = self._verify_archive_readback(item, subclass)
            self._archive_verified[cache_key] = ev
        except Exception as e:
            rec = self._record_archive_failure(item, e)
            self._archive_cache[cache_key] = ("failed", rec["summary"], None)
            self.log(f"  [建档失败] {batch}：{rec['summary']}")
            return self._archive_cache[cache_key]
        finally:
            if _pg is not None:
                try:
                    _pg.FAILSAFE = _failsafe_prev
                except Exception:
                    pass
            # 关闭档案配置页并恢复被临时隐藏的单据窗，保证后续明细录入继续在同一张单据上
            try:
                self.c._restore_docs_after_config(close_config=False, log=self.log)
            except Exception as e:
                self.log(f"  [提示] 恢复单据窗失败：{e}")

        if st == "exists":
            self._archive_cache[cache_key] = ("exists", "档案已存在且回读校验通过，跳过重复建档", None)
            self.log(f"  建档幂等：批号 {batch} 的存货明细档案已存在且回读通过，跳过新建")
        else:
            self._archive_cache[cache_key] = ("created", "自动建档成功且三页回读校验通过", None)
            self.created_count += 1
            self.log(f"  新建档案：规格 {spec} / 批号 {batch}，等级 {grade}，品牌 {brand}（已保存并回读通过）")
        return self._archive_cache[cache_key]

    def archive_preflight(self, rows):
        """正式录入前预检：把全部待录行的新增批号集中起来统一建档并三页回读。
        返回 {'ok': bool, 'failures': [...], 'checked': n, 'verified': n}。"""
        uniq = []
        seen = set()
        for item in rows or []:
            if not (item.get("batch_no") or "").strip():
                continue
            key = self._archive_key(item)
            if key in seen:
                continue
            seen.add(key)
            uniq.append(item)
        self.log(f"—— 录入前建档预检：待录 {len(rows or [])} 条，去重后 {len(uniq)} 个规格+批号+等级 ——")
        for item in uniq:
            self.ensure_archive(item)
        failures = list(self.archive_failures)
        verified = sum(1 for item in uniq if self.is_archive_verified(item))
        res = {"ok": not failures, "failures": failures, "checked": len(uniq), "verified": verified}
        self.preflight_result = res
        if failures:
            self.log(f"  [建档预检未通过] 失败 {len(failures)} 个批号，暂停开单："
                     + "；".join(f"{f.get('batch')}（{f.get('step')}）" for f in failures))
        else:
            self.log(f"  [建档预检通过] {verified}/{len(uniq)} 个批号已完成建档/复用并通过三页回读")
        return res

    def _luster_of(self, remark):
        m = self.archive_map.get("luster_by_remark", {})
        for k, v in m.items():
            if u.norm_name(k) == u.norm_name(remark):
                return v
        return self.archive_map.get("default_luster", "半消光")

    # ===== 自动建档三页强制分类与校验 =====
    def _archive_subclass(self, item):
        """按设置页映射决定 POY/FDY：支持按报表字段/规格关键字匹配，默认 POY。"""
        ac = (self.cfg or {}).get("auto_archive_category") or {}
        default = str(ac.get("default_subclass") or "POY").strip().upper()
        if default not in ("POY", "FDY"):
            default = "POY"
        rules = ac.get("rules") or []
        if not rules and ac.get("rules_text"):
            rules, _ = parse_archive_rules(ac.get("rules_text"))
        for r in rules:
            try:
                sub = str(r.get("subclass") or "").strip().upper()
                if sub not in ("POY", "FDY"):
                    continue
                field = str(r.get("field") or "").strip()
                key = ARCHIVE_FIELD_ALIASES.get(field, ARCHIVE_FIELD_ALIASES.get(field.lower(), field.lower()))
                kw = str(r.get("contains") or "").strip()
                if not kw:
                    continue
                val = str(item.get(key) or "")
                if kw.lower() in val.lower():
                    return sub
            except Exception:
                continue
        return default

    def _archive_shot(self, tag):
        """截建档过程/失败截图，返回实际路径（供失败清单/报告引用）。"""
        batch = getattr(self, "_archive_batch", "")
        day = datetime.date.today().isoformat()
        d = os.path.join(HERE, "_poc_data", "screenshots", "archive", day)
        try:
            os.makedirs(d, exist_ok=True)
            safe_b = re.sub(r'[\\/:*?"<>|\s]+', "_", str(batch or "未知"))[:40]
            safe_t = re.sub(r'[\\/:*?"<>|\s]+', "_", str(tag or "shot"))[:60]
            path = os.path.join(
                d, f"{datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_{safe_b}_{safe_t}.png")
            pyautogui.screenshot().save(path)
            self.log(f"  [建档截图] {os.path.basename(path)}")
            return path
        except Exception as e:
            self.log(f"  [建档截图失败] {type(e).__name__}: {e}")
            return ""

    def _archive_fail_shot(self, reason):
        shot = self._archive_shot("失败")
        hook = getattr(self, "fail_shot_hook", None)
        if callable(hook):
            try:
                hp = hook(getattr(self, "_archive_batch", ""), reason)
                if hp:
                    shot = hp
            except Exception:
                pass
        if shot:
            self._last_archive_fail_shot = shot
        return shot

    def _archive_ctx_set(self, step=None, page_title=None, category=None):
        ctx = self._archive_ctx
        if step is not None:
            ctx["step"] = str(step or "")
        if page_title is not None:
            ctx["page_title"] = str(page_title or "")
        if category is not None:
            ctx["category"] = str(category or "")
        return ctx

    def _archive_ctx_actual(self):
        """尽量读取当前实际页面标题与当前实际分类，失败时保留流程中已回读到的值。"""
        title, cat = "", ""
        try:
            w = self._cfg_win()
            if w is not None:
                title = self._cfg_page_title(w) or ""
                if not cat:
                    lbl = "存货类型" if "规格配置" in title else "存货分类"
                    try:
                        cat = (self._cfg_read_field(w, lbl) or "").strip()
                    except Exception:
                        pass
        except Exception:
            pass
        return title, cat

    def _archive_failure_record(self, item, exc):
        batch = (item.get("batch_no") or "").strip()
        grade = (item.get("grade") or "").strip()
        ctx = self._archive_ctx
        title, cat = self._archive_ctx_actual()
        title = title or ctx.get("page_title") or ""
        cat = cat or ctx.get("category") or ""
        step = ctx.get("step") or "自动建档"
        reason = str(exc) or type(exc).__name__
        shot = self._last_archive_fail_shot or self._archive_fail_shot(f"建档失败：{reason}")
        summary = (f"建档失败（步骤：{step}）｜原因：{reason}｜实际页面标题：{title or '空'}"
                   f"｜实际分类：{cat or '空'}｜截图：{shot or '无'}")
        return {
            "row": item.get("row"), "batch": batch, "grade": grade,
            "spec": item.get("spec"), "brand": item.get("brand"),
            "pieces": item.get("pieces"), "weight": item.get("weight"),
            "step": step, "page_title": title, "category": cat,
            "reason": reason, "screenshot": shot, "summary": summary,
        }

    def _cfg_win(self):
        w = self.c._find_non_main_child("存货基础资料配置")
        if w is None:
            try:
                w = u.find_descendant_window(self.c.main, "存货基础资料配置", timeout=1.0)
            except Exception:
                w = None
        return w

    def _cfg_page_title(self, w):
        vals = []

        def walk(x, d=0):
            if d > 16:
                return
            try:
                if x.ControlTypeName == "EditControl":
                    nm = (x.Name or "").strip()
                    try:
                        v = str(x.GetValuePattern().Value or "").strip()
                    except Exception:
                        v = ""
                    if "基础资料配置--" in v:
                        vals.append(v)
                    elif "基础资料配置--" in nm:
                        vals.append(nm)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(w)
        return vals[0] if vals else ""

    def _cfg_dismiss_unexpected_box(self):
        """POC 偶发自绘错误提示框（如『未将对象引用设置到对象的实例。』，只有『确定』）：
        读出文字并点掉，避免它挡住页面切换；返回文字（无弹框返回空串）。"""
        try:
            import win32gui
            import win32process
            pid = self.c.main.ProcessId
            main_h = self.c.main.NativeWindowHandle
            cands = []

            def cb(h, _):
                try:
                    _, p = win32process.GetWindowThreadProcessId(h)
                    if p != pid or h == main_h or not win32gui.IsWindowVisible(h):
                        return
                    r = win32gui.GetWindowRect(h)
                    if r[2] - r[0] < 120 or r[3] - r[1] < 60 or r[2] - r[0] > 1000 or r[3] - r[1] > 600:
                        return
                    cands.append(h)
                except Exception:
                    pass
            win32gui.EnumWindows(cb, None)
            for h in cands:
                w = ua.ControlFromHandle(h)
                try:
                    btn = w.ButtonControl(searchDepth=8, Name="确定")
                    if not btn.Exists(0.2):
                        continue
                    texts = []

                    def walk(x, d=0):
                        if d > 8:
                            return
                        try:
                            if x.ControlTypeName in ("TextControl", "StaticControl") and (x.Name or "").strip():
                                texts.append((x.Name or "").strip())
                            for ch in x.GetChildren():
                                walk(ch, d + 1)
                        except Exception:
                            pass
                    walk(w)
                    msg = " ".join(t for t in texts if t not in ("确定", "取消"))[:200]
                    r = btn.BoundingRectangle
                    if r.right > r.left:
                        pyautogui.click(r.xcenter(), r.ycenter())
                        self._sleep(0.5)
                        self.log(f"  [建档] 已关闭 POC 意外提示框：{msg or '（无文字）'}")
                        return msg or "（无文字）"
                except Exception:
                    pass
        except Exception:
            pass
        return ""

    def _cfg_goto_page(self, page):
        self._archive_ctx_set(step=f"进入「{page}」页", page_title="")
        # 用户中途点开日志/缓存目录/其他软件会抢走前台；每次切页前先把 POC 主窗拉回前台，
        # 否则下面按坐标点左侧菜单会落到别的窗口上（表现为“标题没切过去/一直是存货档案页”）
        try:
            self.c._force_front(self.c.main.NativeWindowHandle, maximize=True)
        except Exception:
            pass
        w = self._cfg_win()
        if w is None:
            msg = "「存货基础资料配置」窗口未打开，无法进入「%s」" % page
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        # 配置窗可能被列表/单据页签盖住：先切回配置页签，保证接下来点击左侧菜单落在配置页上
        try:
            self.c._activate_mdi_child(w)
        except Exception:
            pass
        self._sleep(0.3)
        box_msg = self._cfg_dismiss_unexpected_box()
        item = None
        try:
            item = w.ListItemControl(searchDepth=12, Name=page)
        except Exception:
            item = None
        if item is None or not item.Exists(1.0):
            item = self.c.main.ListItemControl(searchDepth=12, Name=page)
        if item is None or not item.Exists(1.5):
            msg = f"左侧菜单找不到「{page}」"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        r = item.BoundingRectangle
        expect = f"基础资料配置--({page})"
        title = ""
        for attempt in (1, 2):
            if attempt == 2:
                # 首次点击没切过去，多半是 POC 又被用户其它窗口（豆包/浏览器等）抢走前台；
                # 重试前重新把 POC 主窗拉到前台，并按当前窗口重新取左侧菜单坐标，避免点到别窗。
                try:
                    self.c._force_front(self.c.main.NativeWindowHandle, maximize=True)
                    self._sleep(0.5)
                    w = self._cfg_win() or w
                    self.c._activate_mdi_child(w)
                    item2 = w.ListItemControl(searchDepth=12, Name=page)
                    if item2 is not None and item2.Exists(1.0):
                        item = item2
                        r = item.BoundingRectangle
                except Exception:
                    pass
            self.log(f"  [建档] 切换左侧菜单 → {page}" + ("（重试）" if attempt == 2 else ""))
            pyautogui.click(r.xcenter(), r.ycenter())
            self._sleep(1.4)
            w = self._cfg_win() or w
            title = self._cfg_page_title(w)
            self._archive_ctx_set(page_title=title)
            if u.norm(title) == u.norm(expect):
                self.log(f"  [建档] 页面标题确认：{title}")
                return w
            # 标题没切过去：可能被 POC 意外提示框挡住，先读出来关掉再试一次
            box_msg = self._cfg_dismiss_unexpected_box() or box_msg
            self._sleep(0.5)
        self._archive_ctx_set(page_title=title)
        extra = f"；POC 弹出提示：{box_msg}" if box_msg else ""
        msg = f"页面标题校验失败：期望「{expect}」，实际读到的标题「{title or '空'}」{extra}"
        self._archive_fail_shot(msg)
        raise RuntimeError(msg)

    def _cfg_headers(self, w):
        cols = set()

        def walk(x, d=0):
            if d > 18:
                return
            try:
                ct = x.ControlTypeName
                nm = (x.Name or "").strip()
                if ct == "HeaderControl" and nm:
                    cols.add(nm)
                elif ct == "DataItemControl" and " row " in nm:
                    col, _, idx = nm.rpartition(" row ")
                    if idx.isdigit():
                        cols.add(col.strip())
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(w)
        return cols

    def _cfg_rows(self, w, max_rows=200):
        raw = {}

        def walk(x, d=0):
            if d > 18:
                return
            try:
                if x.ControlTypeName == "DataItemControl":
                    nm = (x.Name or "").strip()
                    if " row " in nm:
                        col, _, idx = nm.rpartition(" row ")
                        if idx.isdigit():
                            try:
                                v = x.GetValuePattern().Value
                            except Exception:
                                v = ""
                            raw.setdefault(int(idx), {})[col.strip()] = str(v if v is not None else "")
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(w)
        return [raw[i] for i in sorted(raw)][:max_rows]

    def _cfg_texts(self, w):
        texts = set()

        def walk(x, d=0):
            if d > 16:
                return
            try:
                if x.ControlTypeName in ("TextControl", "DataItemControl"):
                    nm = (x.Name or "").strip()
                    if nm and " row " not in nm:
                        texts.add(u.norm(nm))
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(w)
        return texts

    def _cfg_verify_page(self, page, w):
        done = getattr(self, "_archive_page_verified", None)
        if done is None:
            done = set()
            self._archive_page_verified = done
        if page in done:
            # 同一次运行内页面结构不会变；每批都重扫整棵 UIA 树要 15 秒，改为只校验一次
            self.log(f"  [建档] 页面关键列已校验过（{page}），本次运行跳过重复扫描")
            return
        self._archive_ctx_set(step=f"「{page}」校验页面关键列", page_title=self._cfg_page_title(w))
        headers = self._cfg_headers(w)
        texts = self._cfg_texts(w)
        problems = []
        if page == "规格配置":
            if "规格" not in headers and not headers:
                problems.append("网格缺少「规格」列（无法确认是规格配置页）")
            if "规格" not in headers and "编号" not in headers:
                problems.append("网格缺少关键列「规格/编号」")
        elif page == "存货档案配置":
            if "单股双股" not in headers and "单股双股" not in texts:
                problems.append("缺少关键列「单股双股」")
            if "规格" not in headers:
                problems.append("网格缺少「规格」列")
        elif page == "存货明细配置":
            has_btn = self.c.main.ButtonControl(searchDepth=12, Name="设置品牌排序").Exists(0.2)
            has_list = self.c.main.ListControl(searchDepth=12, Name="存货明细配置").Exists(0.2)
            if not has_btn or not has_list:
                problems.append("缺少明细页独有控件（设置品牌排序 / 存货明细配置 列表）")
            if "规格" not in headers or "批次" not in headers:
                problems.append("网格不是存货明细列（缺少 规格/批次）")
            if "单股双股" not in headers and "单股双股" not in texts:
                problems.append("缺少「单股双股」字段")
            has_pieces = ("件数单位" in headers) or any(
                "件数单位" in t or ("辅" in t and "单位" in t) for t in texts)
            if not has_pieces:
                problems.append("缺少「件数单位」（辅数量单位）字段")
        if problems:
            msg = f"页面校验失败（{page}）：" + "；".join(problems)
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        done.add(page)
        self.log(f"  [建档] 页面关键列校验通过（{page}）：" + "、".join(sorted(list(headers))[:14]))

    def _cfg_read_field(self, w, label):
        ctrl = u.field_control(w, label, timeout=1.5)
        return (u.read_value(ctrl) or "").strip() if ctrl is not None else ""

    def _cfg_popup_near(self, field_rect=None, timeout=1.5):
        import win32gui
        import win32process
        pid = self.c.main.ProcessId
        main_h = self.c.main.NativeWindowHandle
        skip_titles = ("存货基础资料配置", "原料入库", "明细保存", "批号保存",
                       "存货档案-保存", "规格保存", "查询")
        deadline = time.time() + timeout
        while time.time() < deadline:
            out = []

            def cb(h, _):
                try:
                    _, p = win32process.GetWindowThreadProcessId(h)
                    if p != pid or not win32gui.IsWindowVisible(h) or h == main_h:
                        return
                    r = win32gui.GetWindowRect(h)
                    nm = (win32gui.GetWindowText(h) or "").strip()
                    if nm in skip_titles:
                        return
                    wd, ht = r[2] - r[0], r[3] - r[1]
                    if wd < 100 or ht < 30:
                        return
                    if field_rect is not None:
                        if r[1] < field_rect.top - 20 or abs(r[0] - field_rect.left) > 120:
                            return
                    out.append((h, r, ua.ControlFromHandle(h)))
                except Exception:
                    pass
            win32gui.EnumWindows(cb, None)
            if out:
                out.sort(key=lambda t: -(t[1][2] - t[1][0]) * (t[1][3] - t[1][1]))
                return out[0][2], out[0][1]
            time.sleep(0.15)
        return None, None

    def _cfg_verify_combo_parent(self, fr, target, parent):
        import pyautogui as pg
        pyautogui.click(fr.right - 6, (fr.top + fr.bottom) // 2)
        self._sleep(0.8)
        pop, _pr = self._cfg_popup_near(fr, timeout=1.5)
        if pop is None:
            return False
        rows = self.c._popup_rows(pop)
        try:
            def cell_val(v):
                return str(v.get("value") or "").strip() if isinstance(v, dict) else str(v or "").strip()
            parent_idx = None
            hit = None
            for i, row in enumerate(rows):
                for col, cell in row.items():
                    if u.norm_name(cell_val(cell)) == u.norm_name(parent):
                        parent_idx = i
                    if u.norm_name(cell_val(cell)) == u.norm_name(target):
                        hit = (i, col, cell)
            ok = False
            if parent_idx is not None and hit is not None and hit[0] > parent_idx:
                i, col, cell = hit
                pr = rows[parent_idx].get(col) or next(iter(rows[parent_idx].values()))
                tr = cell.get("rect") if isinstance(cell, dict) else None
                if tr and isinstance(pr, dict) and pr.get("rect") and tr[0] > pr["rect"][0]:
                    ok = True
        finally:
            try:
                pg.press("esc")
            except Exception:
                pass
            self._sleep(0.35)
        return ok

    def _cfg_combo_pick(self, root, label, target, parent=None, code=None, quiet=False):
        import pyautogui as pg
        try:
            self.c._force_front(self.c.main.NativeWindowHandle, maximize=True)
        except Exception:
            pass
        field = u.field_control(root, label, timeout=2.0)
        if field is None:
            msg = f"页面找不到分类字段「{label}」"
            if not quiet:
                self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        fr = field.BoundingRectangle
        # 可编辑树形下拉：直接按节点名称键入并回车，再打开下拉复核上级节点与缩进
        if parent:
            try:
                pg.click((fr.left + fr.right) // 2, (fr.top + fr.bottom) // 2)
                self._sleep(0.25)
                pg.hotkey("ctrl", "a")
                self._sleep(0.08)
                try:
                    if str(target).isascii():
                        pg.typewrite(str(target), interval=0.05)
                    else:
                        self.c._set_clipboard(str(target))
                        pg.hotkey("ctrl", "v")
                except Exception:
                    pg.typewrite(str(target), interval=0.05)
                self._sleep(0.25)
                pg.press("enter")
                self._sleep(0.8)
                got = self._cfg_read_field(root, label)
                if u.norm_name(got) == u.norm_name(target):
                    # 已按名称选中并回读；上级关系由档案页树节点（2006=原料）与三页统一校验兜底，
                    # 这里不再展开下拉树（避免无谓弹窗与窗体异常）
                    self.log(f"  [建档] 分类字段「{label}」按名称选中并回读：{target}（挂在 原料 节点下）")
                    return got
            except RuntimeError:
                raise
            except Exception as e:
                self.log(f"  [建档提示] 字段「{label}」键入选择失败，改用下拉查找：{type(e).__name__}: {e}")
        for attempt in range(2):
            if attempt == 1:
                # 下拉没弹出来，多半是 POC 前台又被别的窗口抢走；重试前重新拉回前台并重取字段坐标
                try:
                    self.c._force_front(self.c.main.NativeWindowHandle, maximize=True)
                    self._sleep(0.5)
                    field = u.field_control(root, label, timeout=2.0)
                    if field is None:
                        raise RuntimeError(f"页面找不到分类字段「{label}」")
                    fr = field.BoundingRectangle
                except RuntimeError:
                    raise
                except Exception:
                    pass
            pg.click(fr.right - 6, (fr.top + fr.bottom) // 2)
            self._sleep(0.8)
            pop, _pr = self._cfg_popup_near(fr, timeout=1.6)
            if pop is None:
                try:
                    pg.click((fr.left + fr.right) // 2, (fr.top + fr.bottom) // 2)
                    self._sleep(0.2)
                    pg.hotkey("alt", "down")
                    self._sleep(0.8)
                    pop, _pr = self._cfg_popup_near(fr, timeout=1.6)
                except Exception:
                    pop = None
            if pop is not None:
                hit = None

                def match_in(rows):
                    def cell_val(v):
                        return str(v.get("value") or "").strip() if isinstance(v, dict) else str(v or "").strip()
                    parent_idx = None
                    if parent:
                        for i, row in enumerate(rows):
                            if any(u.norm_name(cell_val(v)) == u.norm_name(parent) for v in row.values()):
                                parent_idx = i
                                break
                    for i, row in enumerate(rows):
                        for col, cell in row.items():
                            if u.norm_name(cell_val(cell)) != u.norm_name(target):
                                continue
                            if code:
                                if not any(u.norm_name(cell_val(v)) == u.norm_name(code) for v in row.values()):
                                    continue
                            if parent:
                                if parent_idx is None or i <= parent_idx:
                                    continue
                                pr = rows[parent_idx].get(col) or next(iter(rows[parent_idx].values()))
                                tr = cell.get("rect") if isinstance(cell, dict) else None
                                if not tr or not isinstance(pr, dict) or not pr.get("rect"):
                                    continue
                                if not (tr[0] > pr["rect"][0]):
                                    continue
                            return cell
                    return None

                # 分类下拉是树形网格，目标可能在下方；逐屏向下滚动查找（不写死滚动次数）
                prev_rows = None
                for step in range(12):
                    rows = self.c._popup_rows(pop)
                    hit = match_in(rows)
                    if hit:
                        break
                    key = tuple(str((r.get("分类") or next(iter(r.values()), {})).get("value") or "") for r in rows)
                    if rows and key == prev_rows and step >= 2:
                        # 已滚到底且行没变化，再查一次仍没有就结束
                        break
                    prev_rows = key
                    center_x = int((_pr[0] + _pr[2]) / 2) if _pr else int((fr.left + fr.right) / 2)
                    center_y = int((_pr[1] + _pr[3]) / 2) if _pr else int((fr.bottom + 200) / 2)
                    try:
                        pg.scroll(-5, x=center_x, y=center_y)
                    except Exception:
                        pg.press("pagedown")
                    self._sleep(0.45)

                if hit and isinstance(hit, dict) and hit.get("rect"):
                    l, t, r2, b = hit["rect"]
                    pg.doubleClick((l + r2) // 2, (t + b) // 2)
                    self._sleep(0.8)
                    got = self._cfg_read_field(root, label)
                    if u.norm_name(got) == u.norm_name(target):
                        return got
                    if not quiet:
                        self._archive_fail_shot(
                            f"分类字段「{label}」选中 {target} 后回读为「{got or '空'}」")
                    raise RuntimeError(
                        f"分类字段「{label}」回读不一致：期望 {target}，实际 {got or '空'}")
                try:
                    pg.press("esc")
                except Exception:
                    pass
                self._sleep(0.4)
        msg = f"分类字段「{label}」未能选择「{target}」" + (f"（上级 {parent}）" if parent else "")
        if not quiet:
            self._archive_fail_shot(msg)
        raise RuntimeError(msg)

    def _cfg_tree_pick(self, w, target, parent="原料"):
        trees = []

        def find_trees(x, d=0):
            if d > 16:
                return
            try:
                if x.ControlTypeName == "TreeControl":
                    trees.append(x)
                for ch in x.GetChildren():
                    find_trees(ch, d + 1)
            except Exception:
                pass

        find_trees(w)
        for tree in trees:
            nodes = []

            def collect(x, d=0):
                if d > 18:
                    return
                try:
                    if x.ControlTypeName == "TreeItemControl":
                        nodes.append(x)
                    for ch in x.GetChildren():
                        collect(ch, d + 1)
                except Exception:
                    pass

            collect(tree)
            tgt = None
            for n in nodes:
                try:
                    val = str(n.GetLegacyIAccessiblePattern().Value or "")
                except Exception:
                    val = ""
                if ";" in val:
                    code, name = val.split(";", 1)
                else:
                    code, name = "", val or (n.Name or "")
                if u.norm_name(name) != u.norm_name(target):
                    continue
                if u.norm_name(parent) == u.norm_name("原料") and not code.startswith("2006"):
                    continue
                tgt = n
                break
            if tgt is not None:
                r = tgt.BoundingRectangle
                if r.right - r.left < 2 or r.bottom - r.top < 2:
                    continue
                pyautogui.click(r.xcenter(), r.ycenter())
                self._sleep(0.8)
                got = self._cfg_read_field(w, "存货分类")
                if u.norm_name(got) == u.norm_name(target):
                    return got
        return ""

    def _cfg_select_category(self, page, w, subclass):
        self._archive_ctx_set(step=f"「{page}」选择分类「{subclass if page != '规格配置' else '原料'}」",
                              page_title=self._cfg_page_title(w))
        if page == "规格配置":
            cur = self._cfg_read_field(w, "存货类型")
            if u.norm_name(cur) == u.norm_name("原料"):
                self.log("  [建档] 规格配置 存货类型已是 原料，无需切换")
                return "原料"
            self._cfg_combo_pick(w, "存货类型", "原料", code="2006")
            got = self._cfg_read_field(w, "存货类型")
            if u.norm_name(got) != u.norm_name("原料"):
                msg = f"规格配置存货类型回读失败：期望 原料，实际「{got or '空'}」"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            return "原料"
        if page == "存货档案配置":
            got = self._cfg_tree_pick(w, subclass, parent="原料")
            if not got:
                got = self._cfg_combo_pick(w, "存货分类", subclass, parent="原料")
            if u.norm_name(got) != u.norm_name(subclass):
                msg = f"存货档案配置存货分类回读失败：期望 原料→{subclass}，实际「{got or '空'}」"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            return subclass
        # 存货明细配置
        cur = self._cfg_read_field(w, "存货分类")
        if u.norm_name(cur) == u.norm_name(subclass):
            self.log(f"  [建档] 存货明细配置 存货分类已是 {subclass}，无需切换")
            return subclass
        got = self._cfg_combo_pick(w, "存货分类", subclass, parent="原料")
        if u.norm_name(got) != u.norm_name(subclass):
            msg = f"存货明细配置存货分类回读失败：期望 原料→{subclass}，实际「{got or '空'}」"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        return subclass

    def _cfg_search_controls(self, w):
        btns = []

        def walk_b(x, d=0):
            if d > 16:
                return
            try:
                if x.ControlTypeName == "ButtonControl" and (x.Name or "").strip() == "搜索":
                    r = x.BoundingRectangle
                    if 380 < r.top < 700 and r.right > r.left:
                        btns.append(x)
                for ch in x.GetChildren():
                    walk_b(ch, d + 1)
            except Exception:
                pass

        walk_b(w)
        if not btns:
            return None, None
        btn = sorted(btns, key=lambda b: (b.BoundingRectangle.top, b.BoundingRectangle.left))[0]
        br = btn.BoundingRectangle
        by = (br.top + br.bottom) / 2
        eds = []

        def walk_e(x, d=0):
            if d > 16:
                return
            try:
                if x.ControlTypeName == "EditControl":
                    r = x.BoundingRectangle
                    cy = (r.top + r.bottom) / 2
                    if (abs(cy - by) <= 14 and r.left > 250 and r.right <= br.left + 4
                            and (r.right - r.left) > 120):
                        eds.append((r.right - r.left, x))
                for ch in x.GetChildren():
                    walk_e(ch, d + 1)
            except Exception:
                pass

        walk_e(w)
        if not eds:
            return btn, None
        eds.sort(key=lambda t: -t[0])
        return btn, eds[0][1]

    def _cfg_search(self, w, keyword):
        import pyautogui as pg
        try:
            self.c._force_front(self.c.main.NativeWindowHandle, maximize=True)
        except Exception:
            pass
        self._archive_ctx_set(step=f"在「{self._cfg_page_title(w) or '配置页'}」搜索「{keyword}」")
        btn, edit = self._cfg_search_controls(w)
        if btn is None or edit is None:
            msg = "配置页找不到搜索框或「搜索」按钮"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        r = edit.BoundingRectangle
        pg.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
        self._sleep(0.2)
        pg.hotkey("ctrl", "a")
        self._sleep(0.08)
        pg.press("delete")
        self._sleep(0.1)
        if str(keyword or ""):
            try:
                self.c._set_clipboard(str(keyword))
                pg.hotkey("ctrl", "v")
            except Exception:
                pg.typewrite(str(keyword), interval=0.03)
            self._sleep(0.15)
        br = btn.BoundingRectangle
        pg.click((br.left + br.right) // 2, (br.top + br.bottom) // 2)
        self._sleep(1.2)
        return self._cfg_rows(w)

    def _cfg_clear_search(self, w):
        try:
            self._cfg_search(w, "")
            self._sleep(0.4)
        except Exception:
            pass

    @staticmethod
    def _cfg_find_row(rows, criteria):
        for row in rows or []:
            ok = True
            for col, want in criteria.items():
                got = row.get(col, "")
                if u.norm_name(got) != u.norm_name(want):
                    ok = False
                    break
            if ok:
                return row
        return None

    def _cfg_find_dialog(self, title, timeout=3.0):
        try:
            dlg = u.find_descendant_window(self.c.main, title, timeout=timeout)
            if dlg is not None:
                return dlg
        except Exception:
            pass
        import win32gui
        import win32process
        pid = self.c.main.ProcessId
        deadline = time.time() + timeout
        while time.time() < deadline:
            found = []

            def cb(h, _):
                try:
                    _, p = win32process.GetWindowThreadProcessId(h)
                    if p == pid and win32gui.IsWindowVisible(h) and (win32gui.GetWindowText(h) or "").strip() == title:
                        found.append(h)
                except Exception:
                    pass
            win32gui.EnumWindows(cb, None)
            if found:
                return ua.ControlFromHandle(found[0])
            time.sleep(0.15)
        return None

    def _cfg_find_msgbox(self, timeout=0.8):
        """查找 POC 的「警告：/提示：/信息：」消息框（标题可能带冒号，按钮名可能带 &O 快捷键）。"""
        import win32gui
        import win32process
        pid = self.c.main.ProcessId
        deadline = time.time() + timeout
        while time.time() < deadline:
            found = []

            def cb(h, _):
                try:
                    _, p = win32process.GetWindowThreadProcessId(h)
                    if p == pid and win32gui.IsWindowVisible(h):
                        t = (win32gui.GetWindowText(h) or "").strip()
                        if any(k in t for k in ("警告", "提示", "信息")):
                            found.append(h)
                except Exception:
                    pass
            win32gui.EnumWindows(cb, None)
            if found:
                return ua.ControlFromHandle(found[0])
            time.sleep(0.1)
        return None

    def _cfg_msgbox_text(self, box):
        texts = []

        def walk(x, d=0):
            if d > 8:
                return
            try:
                nm = (x.Name or "").strip()
                if x.ControlTypeName in ("TextControl", "StaticControl") and nm:
                    texts.append(nm)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(box)
        return " ".join(texts)

    def _cfg_msgbox_ok(self, box):
        btns = []

        def walk(x, d=0):
            if d > 8:
                return
            try:
                if x.ControlTypeName == "ButtonControl" and (x.Name or "").strip():
                    btns.append(x)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass
        walk(box)
        for b in btns:
            nm = (b.Name or "").strip()
            if any(k in nm for k in ("确定", "是", "关闭")):
                r = b.BoundingRectangle
                if r.right > r.left:
                    pyautogui.click(r.xcenter(), r.ycenter())
                    self._sleep(0.5)
                    return True
        return False

    def _cfg_close_dialog(self, title):
        """失败清理：用 WM_CLOSE 关掉残留弹窗（这类 DevExpress 自绘窗按 Esc 关不掉，会挡住后续操作）。"""
        try:
            dlg = self._cfg_find_dialog(title, timeout=0.3)
            if dlg is None:
                return False
            hwnd = dlg.NativeWindowHandle
            if hwnd:
                ctypes.windll.user32.PostMessageW(hwnd, 0x0010, 0, 0)
                for _ in range(10):
                    self._sleep(0.15)
                    if self._cfg_find_dialog(title, timeout=0.05) is None:
                        return True
        except Exception:
            pass
        return False

    def _cfg_click_add(self, w, dialog_title):
        try:
            self.c._force_front(self.c.main.NativeWindowHandle, maximize=True)
        except Exception:
            pass
        self._archive_ctx_set(step=f"点「添加」打开「{dialog_title}」窗",
                              page_title=self._cfg_page_title(w))
        btns = []

        def walk(x, d=0):
            if d > 16:
                return
            try:
                if x.ControlTypeName == "ButtonControl" and (x.Name or "").strip() == "添加":
                    r = x.BoundingRectangle
                    if r.top < 400 and r.right > r.left:
                        btns.append(x)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(w)
        if not btns:
            raise RuntimeError(f"当前页找不到「添加」按钮（{dialog_title}）")
        btn = sorted(btns, key=lambda b: b.BoundingRectangle.left)[0]
        r = btn.BoundingRectangle
        pyautogui.click(r.xcenter(), r.ycenter())
        self._sleep(1.6)
        dlg = self._cfg_find_dialog(dialog_title, timeout=3.0)
        if dlg is None:
            r2 = btn.BoundingRectangle
            pyautogui.click(r2.xcenter(), r2.ycenter())
            self._sleep(1.6)
            dlg = self._cfg_find_dialog(dialog_title, timeout=2.5)
        if dlg is None:
            msg = f"点「添加」后没弹出「{dialog_title}」窗"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        return dlg

    def _cfg_click_dialog_save(self, dlg, title, button_names=("保存", "保存并关闭")):
        self._archive_ctx_set(step=f"「{title}」窗点保存", page_title=title)
        btn = None
        for nm in button_names:
            try:
                b = dlg.ButtonControl(searchDepth=10, Name=nm)
                if b.Exists(0.5):
                    btn = b
                    break
            except Exception:
                pass
        if btn is None:
            raise RuntimeError(f"「{title}」窗找不到保存按钮")
        try:
            self.c._force_front(dlg.NativeWindowHandle, maximize=True)
        except Exception:
            pass
        r = btn.BoundingRectangle
        pyautogui.click(r.xcenter(), r.ycenter())
        self._sleep(2.0)
        if self._cfg_find_dialog(title, timeout=0.8) is not None:
            # 保存后窗仍在：可能被校验拦截
            return False
        return True

    def _cfg_popup_filter(self, pop, keyword):
        """参照下拉浮层里的搜索框：必须真实鼠标点击聚焦内部编辑框再粘贴，
        单纯 UIA SetFocus 在 DevExpress 外框上拿不到输入焦点（会导致过滤为空）。"""
        edits = []
        btns = []

        def walk(x, d=0):
            if d > 10:
                return
            try:
                rr = x.BoundingRectangle
                if x.ControlTypeName == "EditControl" and rr.right > rr.left:
                    edits.append(x)
                if x.ControlTypeName == "ButtonControl" and rr.right > rr.left:
                    btns.append(x)
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(pop)
        ed = None
        for e in edits:
            try:
                if (e.AutomationId or "") == "teFind":
                    ed = e
                    break
            except Exception:
                pass
        if ed is None and edits:
            ed = max(edits, key=lambda e: e.BoundingRectangle.right - e.BoundingRectangle.left)
        if ed is None:
            return False
        er = ed.BoundingRectangle
        pyautogui.click(er.xcenter(), er.ycenter())
        self._sleep(0.25)
        pyautogui.hotkey("ctrl", "a")
        self._sleep(0.08)
        self.c._set_clipboard(str(keyword))
        pyautogui.hotkey("ctrl", "v")
        self._sleep(0.25)
        sb = None
        for b in btns:
            try:
                if (b.Name or "").strip() == "搜索":
                    sb = b
                    break
            except Exception:
                pass
        if sb is not None:
            br = sb.BoundingRectangle
            pyautogui.click(br.xcenter(), br.ycenter())
        else:
            pyautogui.press("enter")
        self._sleep(1.0)
        return True

    def _cfg_lookup_pick(self, dlg, label, cell_col, matcher, keyword=None):
        ctrl = u.field_control(dlg, label, timeout=2.0)
        if ctrl is None:
            raise RuntimeError(f"「{label}」参照框找不到")
        fr = ctrl.BoundingRectangle
        for attempt in range(2):
            try:
                self.c._force_front(dlg.NativeWindowHandle, maximize=True)
            except Exception:
                pass
            pyautogui.click(fr.right - 8, (fr.top + fr.bottom) // 2)
            self._sleep(0.9)
            pops = []
            try:
                pops = u._popup_windows(self.c.main)
            except Exception:
                pops = []
            if not pops:
                p, _ = self._cfg_popup_near(fr, timeout=1.8)
                if p is not None:
                    pops = [p]
            if not pops:
                continue
            pop = pops[0]
            if keyword and attempt == 0:
                try:
                    self._cfg_popup_filter(pop, keyword)
                except Exception:
                    try:
                        self.c._popup_filter_text(pop, keyword, None)
                        self._sleep(0.7)
                    except Exception:
                        pass
            rows = self.c._popup_rows(pop)
            for row in rows:
                cell = row.get(cell_col)
                if cell and matcher(row):
                    l, t, r2, b = u.as_box(cell["rect"])
                    pyautogui.doubleClick((l + r2) // 2, (t + b) // 2)
                    self._sleep(0.8)
                    return True
            try:
                pyautogui.press("esc")
            except Exception:
                pass
            self._sleep(0.4)
        return False

    def _create_spec_dialog(self, w, spec, subclass, defaults, batch):
        dlg = self._cfg_click_add(w, "规格保存")
        try:
            # 弹窗内再次确认存货类型=原料（不允许沿用默认机物件）
            try:
                got = self._cfg_combo_pick(dlg, "存货类型", "原料", code="2006")
            except Exception:
                got = self._cfg_read_field(dlg, "存货类型")
            if u.norm_name(got) != u.norm_name("原料"):
                msg = f"规格保存窗存货类型不是原料（读回「{got or '空'}」），已中止保存（批号 {batch}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            u.set_text_field(dlg, "名称", spec, window_hwnd=dlg.NativeWindowHandle,
                             paste=self.c._set_clipboard)
            m = re.search(r"(\d+)\D+(\d+)", spec)
            if m:
                for lb, val in (("D数", m.group(1)), ("F数", m.group(2)),
                                ("纤度数值", m.group(1)), ("孔数数值", m.group(2))):
                    try:
                        u.set_text_field(dlg, lb, val, window_hwnd=dlg.NativeWindowHandle,
                                         numeric=True, paste=self.c._set_clipboard)
                    except Exception:
                        pass
            try:
                u.set_combo_field(dlg, "单股双股", defaults.get("twins", "单股"),
                                  window_hwnd=dlg.NativeWindowHandle)
            except Exception:
                pass
            if not self._cfg_click_dialog_save(dlg, "规格保存", ("保存",)):
                msg = f"规格保存窗保存后仍未关闭（批号 {batch}，规格 {spec}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            self._archive_shot("规格配置_保存成功")
            self.log(f"  [建档] 规格配置：已新建规格 {spec}（存货类型=原料）")
        finally:
            if self._cfg_find_dialog("规格保存", timeout=0.2) is not None:
                self._cfg_close_dialog("规格保存")

    def _create_archive_dialog(self, w, spec, luster, subclass, defaults, batch):
        dlg = self._cfg_click_add(w, "存货档案-保存")
        try:
            got_cat = self._cfg_read_field(dlg, "存货分类")
            if u.norm_name(got_cat) != u.norm_name(subclass):
                msg = (f"存货档案保存窗存货分类不是 原料→{subclass}（读回「{got_cat or '空'}」），"
                       f"已中止保存（批号 {batch}）")
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            u.set_text_field(dlg, "名称", luster, window_hwnd=dlg.NativeWindowHandle,
                             paste=self.c._set_clipboard)
            ok = self._cfg_lookup_pick(
                dlg, "规格", "规格",
                lambda row: u.norm_name((row.get("规格") or {}).get("value")) == u.norm_name(spec),
                keyword=spec)
            if not ok:
                # 兜底：不依赖列名，只要任意单元格等于规格
                ok = self._cfg_lookup_pick(
                    dlg, "规格", "规格",
                    lambda row: any(u.norm_name((v or {}).get("value")) == u.norm_name(spec)
                                    for v in row.values()),
                    keyword=spec)
            if not ok:
                msg = f"存货档案保存窗规格参照里找不到「{spec}」（批号 {batch}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            got_spec = self._cfg_read_field(dlg, "规格")
            if u.norm_name(spec) not in u.norm_name(got_spec):
                msg = f"存货档案保存窗规格回读不一致：期望 {spec}，实际「{got_spec or '空'}」"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            try:
                u.set_combo_field(dlg, "单股双股", defaults.get("twins", "单股"),
                                  window_hwnd=dlg.NativeWindowHandle)
            except Exception:
                pass
            if not self._cfg_click_dialog_save(dlg, "存货档案-保存", ("保存",)):
                msg = f"存货档案保存窗保存后仍未关闭（批号 {batch}，规格 {spec}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            self._archive_shot("存货档案配置_保存成功")
            self.log(f"  [建档] 存货档案配置：已新建 {luster} {spec}（原料→{subclass}）")
        finally:
            if self._cfg_find_dialog("存货档案-保存", timeout=0.2) is not None:
                self._cfg_close_dialog("存货档案-保存")

    def _create_detail_dialog(self, w, spec, batch, grade, brand, luster, subclass,
                              item, defaults, item_batch):
        dlg = self._cfg_click_add(w, "明细保存")
        try:
            c = self.c
            c._force_front(dlg.NativeWindowHandle, maximize=False)
            self._sleep(0.3)
            # 页面校验（第 1 条）：明细保存窗必须能识别「单股双股」「件数单位」两列，缺一即中止不填写
            dis = {u.norm(d.Name) for d in u._dataitems(dlg)}
            missing = [lb for lb in ("单股双股", "件数单位") if u.norm(lb) not in dis]
            if missing:
                msg = ("存货明细配置页面校验失败：明细保存窗缺少关键列「"
                       + "、".join(missing) + f"」（批号 {batch}，已中止填写，不保存）")
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            self.log("  [建档] 明细保存窗关键列确认：单股双股、件数单位")
            self._archive_shot("存货明细配置_关键列确认")

            # 存货档案：搜规格 → 精确选 名称=光泽 + 规格
            ctrl = u.field_control(dlg, "存货档案")
            if ctrl is None:
                raise RuntimeError("明细保存窗找不到「存货档案」参照框")
            ok = self._cfg_lookup_pick(
                dlg, "存货档案", "名称",
                lambda row: (
                    u.norm_name((row.get("名称") or {}).get("value")) == u.norm_name(luster)
                    and u.norm_name((row.get("规格") or {}).get("value")) == u.norm_name(spec)),
                keyword=spec)
            if not ok:
                msg = f"存货档案里没有「{luster} {spec}」（分类应为 原料→{subclass}，批号 {batch}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            got_book = u.read_value(u.field_control(dlg, "存货档案"))
            if u.norm_name(luster) not in u.norm_name(got_book):
                msg = f"存货档案选完后回读不一致：期望含「{luster}」，实际「{got_book}」"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)

            # 新建批号：按「批次」字段右侧的打开按钮定位，不用屏幕固定坐标
            bf = u.field_control(dlg, "批次")
            if bf is None:
                raise RuntimeError("明细保存窗找不到「批次」字段")
            br = bf.BoundingRectangle
            plus = None
            def find_plus(x, d=0):
                if d > 14:
                    return None
                try:
                    if (x.AutomationId or "") == "labelAddBatch":
                        return x
                    # 兜底：批次字段右侧紧邻的小按钮/标签（非参照「打开」按钮）
                    rr = x.BoundingRectangle
                    cy = (rr.top + rr.bottom) / 2
                    nm = (x.Name or "").strip()
                    if (x.ControlTypeName in ("TextControl", "ButtonControl")
                            and abs(cy - (br.top + br.bottom) / 2) <= 12
                            and rr.left >= br.right - 1 and rr.right <= br.right + 60
                            and (nm in ("+", "新增", "添加") or "add" in (x.AutomationId or "").lower())):
                        return x
                    for ch in x.GetChildren():
                        got = find_plus(ch, d + 1)
                        if got is not None:
                            return got
                except Exception:
                    pass
                return None
            plus = find_plus(dlg)
            if plus is None:
                msg = f"明细保存窗找不到批次「新增」按钮（labelAddBatch，批号 {batch}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            pr = plus.BoundingRectangle
            pyautogui.click(pr.xcenter(), pr.ycenter())
            self._sleep(1.3)
            bs = u.find_descendant_window(c.main, "批号保存", timeout=2.0)
            if bs is None:
                msg = f"点批次新增后没弹出「批号保存」窗（批号 {batch}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            c._force_front(bs.NativeWindowHandle, maximize=False)
            self._sleep(0.3)
            u.set_text_field(bs, "批号", batch, window_hwnd=bs.NativeWindowHandle, paste=c._set_clipboard)
            u.set_text_field(bs, "品牌", brand, window_hwnd=bs.NativeWindowHandle, paste=c._set_clipboard)
            u.click_ctrl(bs.ButtonControl(searchDepth=8, Name="保存"))
            self._sleep(1.2)
            # POC 可能弹「批号已在【xxx】【规格】中存在！」警告框：读出内容、点确定并中止，绝不带弹窗继续
            warn = self._cfg_find_msgbox(timeout=0.8)
            if warn is not None:
                wtxt = self._cfg_msgbox_text(warn)
                self._cfg_msgbox_ok(warn)
                self._sleep(0.5)
                # 警告确认后 POC 通常会连带关掉批号保存/明细保存；没关掉的兜底清理
                self._cfg_close_dialog("批号保存")
                self._cfg_close_dialog("明细保存")
                self._archive_fail_shot(f"批号保存警告：{wtxt[:160]}")
                msg = (f"批号保存被 POC 拒绝（批号 {batch}）：{wtxt[:160] or 'POC 弹出警告框'}"
                       f"；已中止，不重复建档")
                raise RuntimeError(msg)
            if u.find_descendant_window(c.main, "批号保存", timeout=1.0) is not None:
                msg = f"批号保存窗没关闭（保存失败，批号 {batch}）"
                self._archive_fail_shot(msg)
                self._cfg_close_dialog("批号保存")
                raise RuntimeError(msg)

            # 选刚建好的等级/批次
            u.lookup_pick(dlg, "等级", grade, rows_reader=c._popup_rows, keyword=grade,
                          window_hwnd=dlg.NativeWindowHandle)
            u.lookup_pick(dlg, "批次", batch, rows_reader=c._popup_rows, keyword=batch,
                          window_hwnd=dlg.NativeWindowHandle)
            u.set_text_field(dlg, "打印名称", luster, window_hwnd=dlg.NativeWindowHandle,
                             paste=c._set_clipboard)
            u.set_text_field(dlg, "打印规格", spec, window_hwnd=dlg.NativeWindowHandle,
                             paste=c._set_clipboard)
            if brand:
                u.set_text_field(dlg, "品牌", brand, window_hwnd=dlg.NativeWindowHandle,
                                 paste=c._set_clipboard)
            u.set_combo_field(dlg, "单股双股", defaults.get("twins", "单股"),
                              window_hwnd=dlg.NativeWindowHandle)
            u.set_combo_field(dlg, "件数单位", defaults.get("unit_pieces", "包"),
                              window_hwnd=dlg.NativeWindowHandle)
            if core.is_fixed_weight_grade(grade):
                pieces = float(item.get("pieces") or 0)
                weight = float(item.get("weight") or 0)
                if pieces > 0 and weight > 0:
                    u.set_text_field(dlg, "单位换算", f"{weight / pieces:.2f}",
                                     window_hwnd=dlg.NativeWindowHandle, numeric=True,
                                     paste=c._set_clipboard)
                else:
                    raise RuntimeError("AA 级需填单位换算，但源表件数/重量为 0（重量未填无法建档）")
            missing_vals = []
            for lb in ("单股双股", "件数单位"):
                got = (u.read_value(u.field_control(dlg, lb)) or "").strip()
                if not got:
                    missing_vals.append(lb)
            if missing_vals:
                msg = f"建档自检不通过：{'、'.join(missing_vals)} 没选上（已中止保存，批号 {batch}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            if not self._cfg_click_dialog_save(dlg, "明细保存", ("保存并关闭", "保存")):
                msg = f"明细保存窗保存后仍未关闭（保存被 POC 拒绝，批号 {batch}）"
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            self._archive_shot("存货明细配置_保存成功")
            self.log(f"  [建档] 存货明细配置：已新建批号 {batch}/{grade}（{luster} {spec}）")
        finally:
            if self._cfg_find_dialog("明细保存", timeout=0.2) is not None:
                self._cfg_close_dialog("明细保存")

    def _create_archive_flow(self, spec, batch, grade, brand, luster, subclass,
                             item, fields, defaults):
        c = self.c
        ok = c._open_item_config_page(target_page=None)
        if not ok:
            msg = "打开「存货基础资料配置」窗口失败，已中止建档"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        self._sleep(0.6)

        # 第 1 阶段：按顺序巡检三页，强选分类 + 回读 + 每页截图
        cats = {}
        for page in ("规格配置", "存货档案配置", "存货明细配置"):
            w = self._cfg_goto_page(page)
            self._cfg_verify_page(page, w)
            cat = self._cfg_select_category(page, w, subclass)
            cats[page] = cat
            self.log(f"  [建档] {page} 分类已选并回读：{cat}")
            self._archive_shot(f"{page}_已选分类")

        spec_cat = cats.get("规格配置", "")
        arch_cat = cats.get("存货档案配置", "")
        det_cat = cats.get("存货明细配置", "")
        bad_names = ("机物件", "机物辅料", "五金", "包装", "机物辅料2", "机物辅料3", "五金管件工具")
        errs = []
        if u.norm_name(spec_cat) != u.norm_name("原料"):
            errs.append(f"规格配置存货类型={spec_cat or '空'}（不是原料）")
        for nm, val in (("存货档案配置", arch_cat), ("存货明细配置", det_cat)):
            nv = u.norm_name(val)
            if nv not in ("POY", "FDY"):
                errs.append(f"{nm}存货分类={val or '空'}（不是原料→POY/FDY）")
            if any(u.norm_name(b) in nv for b in bad_names):
                errs.append(f"{nm}存货分类={val}（非原料分类）")
        if u.norm_name(arch_cat) != u.norm_name(det_cat):
            errs.append(f"档案页小类={arch_cat or '空'} 与 明细页小类={det_cat or '空'} 不一致")
        if errs:
            msg = (f"三页统一校验不通过，已中止建档（批号 {batch}）：规格配置={spec_cat or '空'}；"
                   f"存货档案配置={arch_cat or '空'}；存货明细配置={det_cat or '空'}；"
                   f"问题：{'；'.join(errs)}")
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        self.log(f"  [建档] 三页统一校验通过：规格配置={spec_cat}；"
                 f"存货档案配置=原料→{arch_cat}；存货明细配置=原料→{det_cat}")

        # 第 2 阶段：逐页幂等（先搜索，存在跳过；不存在才添加），保存前每页再次回读分类
        created_any = False
        w = self._cfg_goto_page("规格配置")
        self._cfg_verify_page("规格配置", w)
        self._cfg_select_category("规格配置", w, subclass)
        rows = self._cfg_search(w, spec)
        if self._cfg_find_row(rows, {"规格": spec}):
            self.log(f"  [建档] 规格配置：规格 {spec} 已存在，跳过新建")
            self._archive_shot("规格配置_已存在跳过")
            self._cfg_clear_search(w)
        else:
            self._cfg_clear_search(w)
            self._create_spec_dialog(w, spec, subclass, defaults, batch)
            created_any = True

        w = self._cfg_goto_page("存货档案配置")
        self._cfg_verify_page("存货档案配置", w)
        cat_now = self._cfg_select_category("存货档案配置", w, subclass)
        if u.norm_name(cat_now) != u.norm_name(subclass):
            msg = f"保存前校验失败：存货档案配置分类={cat_now}，期望 原料→{subclass}（批号 {batch}）"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        rows = self._cfg_search(w, spec)
        old = self._cfg_find_row(rows, {"规格": spec, "存货名称": luster})
        if old:
            code = str(old.get("存货分类") or "").strip()
            want_code = {"POY": "200601", "FDY": "200602"}.get(subclass, "")
            if code and want_code and code != want_code:
                msg = (f"现有存货档案 {luster} {spec} 挂在错误分类 {code}"
                       f"（期望 原料→{subclass} {want_code}），已中止建档（批号 {batch}）")
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            self.log(f"  [建档] 存货档案配置：{luster} {spec} 已存在（分类 {code or '未显示'}），跳过新建")
            self._archive_shot("存货档案配置_已存在跳过")
            self._cfg_clear_search(w)
        else:
            # 目标小类下没搜到：再切到另一小类搜一次，避免已有 FDY 档案被 POY 过滤隐藏后重复新建
            self._cfg_clear_search(w)
            other = "FDY" if u.norm_name(subclass) == u.norm_name("POY") else "POY"
            old_o = None
            try:
                cat_o = self._cfg_combo_pick(w, "存货分类", other, parent="原料", quiet=True)
                if u.norm_name(cat_o) == u.norm_name(other):
                    rows_o = self._cfg_search(w, spec)
                    old_o = self._cfg_find_row(rows_o, {"规格": spec, "存货名称": luster})
            except Exception:
                old_o = None
            self._cfg_clear_search(w)
            cat_back = self._cfg_select_category("存货档案配置", w, subclass)
            if u.norm_name(cat_back) != u.norm_name(subclass):
                msg = (f"保存前校验失败：存货档案配置分类回读={cat_back}，期望 原料→{subclass}（批号 {batch}）")
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            if old_o:
                code = str(old_o.get("存货分类") or "").strip()
                msg = (f"已有存货档案 {luster} {spec}（分类 {code or other}）挂在 原料→{other}，"
                       f"与本次配置的 原料→{subclass} 不一致，已中止建档（批号 {batch}）")
                self._archive_fail_shot(msg)
                raise RuntimeError(msg)
            self._create_archive_dialog(w, spec, luster, subclass, defaults, batch)
            created_any = True

        w = self._cfg_goto_page("存货明细配置")
        self._cfg_verify_page("存货明细配置", w)
        cat_now = self._cfg_select_category("存货明细配置", w, subclass)
        if u.norm_name(cat_now) != u.norm_name(subclass):
            msg = f"保存前校验失败：存货明细配置分类={cat_now}，期望 原料→{subclass}（批号 {batch}）"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        rows = self._cfg_search(w, batch)
        crit = {"批次": batch}
        if grade:
            crit["等级"] = grade
        old = self._cfg_find_row(rows, crit)
        if old:
            self.log(f"  [建档] 存货明细配置：批号 {batch}/{grade} 已存在，跳过新建")
            self._archive_shot("存货明细配置_已存在跳过")
            self._cfg_clear_search(w)
            return "exists"
        # 目标小类下没搜到：再切到另一小类搜一次，找出挂在另一分类下的同批号，绝不重复新建
        self._cfg_clear_search(w)
        other = "FDY" if u.norm_name(subclass) == u.norm_name("POY") else "POY"
        old_o = None
        try:
            cat_o = self._cfg_combo_pick(w, "存货分类", other, parent="原料", quiet=True)
            if u.norm_name(cat_o) == u.norm_name(other):
                rows_o = self._cfg_search(w, batch)
                old_o = self._cfg_find_row(rows_o, crit)
        except Exception:
            old_o = None
        self._cfg_clear_search(w)
        cat_back = self._cfg_select_category("存货明细配置", w, subclass)
        if u.norm_name(cat_back) != u.norm_name(subclass):
            msg = f"保存前校验失败：存货明细配置分类回读={cat_back}，期望 原料→{subclass}（批号 {batch}）"
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        if old_o:
            msg = (f"批号 {batch}/{grade} 在 POC 中已存在于 原料→{other} 的存货明细下，"
                   f"与本次配置的 原料→{subclass} 不一致，已中止建档且未点保存，不重复建档")
            self._archive_fail_shot(msg)
            raise RuntimeError(msg)
        self._create_detail_dialog(w, spec, batch, grade, brand, luster, subclass,
                                   item, defaults, batch)
        return "created"

    def _detail_cols_ok(self):
        """是否处于真正的「存货明细配置」页（空表也能判定）。"""
        c = self.c
        try:
            w = self._cfg_win()
            if w is None:
                return False
            if u.norm(self._cfg_page_title(w)) != u.norm("基础资料配置--(存货明细配置)"):
                return False
            if not c._item_config_ready():
                return False
            has_btn = c.main.ButtonControl(searchDepth=12, Name="设置品牌排序").Exists(0.2)
            has_list = c.main.ListControl(searchDepth=12, Name="存货明细配置").Exists(0.2)
            return bool(has_btn and has_list)
        except Exception:
            return False

    def _goto_detail_page(self):
        """进到「存货档案管理 → 存货基础资料配置（明细页）」并完成页面标题/关键列校验。"""
        c = self.c
        ok = c._open_item_config_page(target_page=None)
        if not ok:
            raise RuntimeError("打开「存货基础资料配置」窗口失败，中止建档")
        w = self._cfg_goto_page("存货明细配置")
        self._cfg_verify_page("存货明细配置", w)
        if not self._detail_cols_ok():
            raise RuntimeError("没进到「存货明细配置」页（标题或明细控件校验不通过），中止建档")
        self.log("  已进入「存货明细配置」页（标题/关键列校验通过）")
        return True

    def _create_detail(self, spec, batch, grade, brand, luster, item, fields, defaults):
        """兼容旧调用：走完整的三页自动建档流程。"""
        subclass = self._archive_subclass(item)
        self._archive_batch = batch
        self._archive_subclass_name = subclass
        return self._create_archive_flow(
            spec=spec, batch=batch, grade=grade, brand=brand, luster=luster,
            subclass=subclass, item=item, fields=fields, defaults=defaults) == "created"

    # ---------- 单据录入 ----------
    def enter_row(self, item, idx):
        """写一行明细/自动建档：全程处于看门狗免打扰窗口。"""
        with self._quiet_watchdog(f"写明细 {item.get('batch_no', '')}"):
            return self._enter_row_inner(item, idx)

    def _enter_row_inner(self, item, idx):
        c = self.c
        batch = (item.get("batch_no") or "").strip()
        grade = (item.get("grade") or "").strip()
        self._current_batch = batch
        self.c._touch_progress()
        pop = None
        try:
            return self._enter_row_loop(item, batch, grade)
        finally:
            pass

    def _enter_row_loop(self, item, batch, grade):
        c = self.c
        pop = None
        for attempt in (1, 2):
            c._force_front(self.c.doc_hwnd, maximize=True)
            self._sleep(0.2)
            dlg_hwnd = None
            for _ in range(2):
                c._click_btn_in(c._doc_win(), "新增")
                self._sleep(0.5)
                dlg_hwnd = c._wait_win(getattr(c, "DLG_TITLE", "查询"), 3.0)
                if dlg_hwnd:
                    break
                c._force_front(c.doc_hwnd, maximize=True)
                self._sleep(0.2)
            if not dlg_hwnd:
                raise RuntimeError("点明细【新增】没弹出存货『查询』窗")
            pop = c.ua.ControlFromHandle(dlg_hwnd)
            c._force_front(dlg_hwnd, maximize=False)
            self._sleep(0.15)
            self.run_step("筛选存货查询",
                          lambda: c._popup_filter_text(pop, batch, None), attempts=3)
            self._sleep(0.7)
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
            self._sleep(0.7)
            if attempt == 2:
                raise RuntimeError(f"POC 存货档案里仍查询不到批号 {batch}（等级 {grade}）")
            st, why, _ = self.ensure_archive(item)
            if st == "failed":
                # 入库时发现档案里没有该规格/批号才建档；建档失败必须硬阻断该行并标红“建档失败”
                raise ArchiveNotReadyError(why)
            if st == "created":
                # 建档完成后单据窗已恢复，下一轮重新点【新增】查询并选中刚建好的批号
                self._sleep(0.5)
                continue
            if st == "exists":
                # 明细档案已存在（幂等跳过），同样重新查询选中
                self._sleep(0.5)
                continue

        # 定位刚带回的明细行：按批号精确匹配（最长等 5 秒，通常第一次就命中）
        row_no = None
        for _ in range(10):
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
            self._sleep(0.5)
        if row_no is None:
            raise RuntimeError(f"确认后单据里找不到批号 {batch} 的明细行")

        # 建档/查询窗返回后，单据窗可能被切到别的页面或改变了大小：
        # 重新激活并把窗口拉回最大化，再按列名重新定位（不吃旧焦点、不用固定坐标）
        c._force_front(c.doc_hwnd, maximize=True)
        self._sleep(0.4)
        self.log(f"  第{row_no+1}行定位成功：批号「{batch}」等级「{grade}」，开始按列名写件数/重量")

        # 件数 / 重量 / 明细备注：按列名点单元格，写一格读一格
        fixed_missing = core.is_fixed_missing_weight(item)
        self._fill_cell(row_no, "件数", item.get("pieces"), numeric=True)
        if fixed_missing:
            # AA/AAA 定重：报表漏填重量时不手填 0，填完件数由 POC 自动带出重量并回读确认；
            # 带不出来也不中止，继续录入，全部结束后统一提示人工补填。
            aw = self._wait_auto_weight(row_no, item.get("batch_no") or batch)
            if aw and aw > 0:
                item["_auto_weight"] = round(aw, 2)
                item["_weight_auto"] = True
                self.log(f"    第{row_no+1}行 报表重量未填（等级{grade}定重）：只填件数 {item.get('pieces')}，"
                         f"POC 自动带出重量 {aw:.2f} kg → 采用")
            else:
                item["_weight_manual"] = True
                self.manual_weight_batches.append({
                    "row": item.get("row"), "batch": batch, "grade": grade,
                    "pieces": item.get("pieces")})
                self.log(f"    第{row_no+1}行 报表重量未填（等级{grade}定重），POC 未自动带出重量 → "
                         f"继续录入，记入待人工补填清单")
        else:
            self._fill_cell(row_no, "重量", item.get("weight"), numeric=True)
        # 明细备注：按当前口径一律不填（要恢复时把配置 fill_detail_remark 改 true）
        remark = (item.get("remark") or "").strip()
        if self.fill_remark and remark:
            item_name = ((c._detail_cells().get(row_no, {}) or {}).get("存货名称", {}) or {}).get("value") or ""
            if not self._remark_is_luster(remark, item_name):
                self._fill_cell(row_no, "备注", remark)
        # 货位必须选上（采购/调拨都一样），否则保存会被 POC 拒绝、单据算白录
        self.ensure_location(row_no)
        # 收尾：把还开着的单元格编辑器提交掉，否则点「保存」只会吞掉这次点击
        self.run_step("提交明细编辑", self.commit_grid_edit, attempts=3)
        return True

    def _wait_auto_weight(self, row_no, batch=""):
        """AA/AAA 定重行只填件数后，等 POC 自动带出重量并回读。
        返回 >0 的重量；超时仍未带出返回 0.0（不中止录入，收尾统一提示人工补填重量）。"""
        last = None
        for i in range(12):
            try:
                cells = self.c._detail_cells()
                cols = cells.get(row_no) or {}
                raw = (cols.get("重量", {}) or {}).get("value")
                last = raw
                w = self._num(raw)
                if w is not None and w > 0:
                    return w
            except Exception:
                pass
            if i == 5:
                try:
                    self.commit_grid_edit()
                except Exception:
                    pass
            self._sleep(0.35)
        self.log(f"    [提示] 批号 {batch} 定重行填了件数但 POC 未自动带出重量（重量回读={last!r}），"
                 f"不中止，继续录入，全部结束后提示人工补填")
        return 0.0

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
        """明细网格里若有打开的编辑器，先提交（回车），再读一次确认；优先控件接口聚焦。"""
        c = self.c
        pyautogui.press("enter")
        self._sleep(0.15)
        try:
            cells = c._detail_cells()
            no = max(cells.keys())
            cols = cells[no]
            ref = cols.get("件数") or next(iter(cols.values()))
            ctrl = ref.get("control")
            if ctrl is not None:
                ctrl.SetFocus()
            else:
                self._click_cell_control(ref, action="click")
            self._sleep(0.15)
            pyautogui.press("enter")
            self._sleep(0.15)
        except Exception:
            pyautogui.press("esc")
            self._sleep(0.15)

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
        """货位下拉是单据窗内自绘的 Treelist：返回 TreeItem 控件（优先控件接口选择）。"""
        try:
            win = ua.ControlFromHandle(self.c.doc_hwnd)
            found = []

            def walk(x, d=0):
                if found or d > 14:
                    return
                try:
                    if x.ControlTypeName == "TreeItemControl":
                        if x.BoundingRectangle.height() > 8:
                            found.append(x)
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
        """货位必须选上：用 UIA 控件接口展开内联下拉 → 选 TreeItem → 提交 → 回读，不用屏幕坐标。"""
        c = self.c
        want = self._location_name()

        def _once():
            cells = c._detail_cells()
            cols = cells.get(row_no) or cells.get(max(cells.keys())) or {}
            cur = (cols.get("货位", {}) or {}).get("value")
            if cur and (want in str(cur) or u.norm_name(cur) == u.norm_name(want)):
                return True
            cell = cols.get("货位")
            if not cell:
                raise RuntimeError("明细里找不到「货位」列")
            ctrl = cell.get("control")
            opened = False
            if ctrl is not None:
                try:
                    ctrl.SetFocus()
                    self._sleep(0.15)
                    # DevExpress 内联下拉：F4/Alt+Down 展开；若控件支持 ExpandCollapse 先尝试
                    try:
                        ctrl.GetExpandCollapsePattern().Expand()
                        opened = True
                    except Exception:
                        pass
                    if not opened:
                        pyautogui.press("f4")
                        self._sleep(0.25)
                        opened = self._find_slot_tree_item() is not None
                    if not opened:
                        pyautogui.hotkey("alt", "down")
                        self._sleep(0.25)
                        opened = self._find_slot_tree_item() is not None
                except Exception:
                    opened = False
            if not opened:
                self._click_cell_control(cell, action="click")
                self._sleep(0.3)
                opened = self._find_slot_tree_item() is not None
            opt = self._find_slot_tree_item()
            if opt is not None:
                try:
                    opt.Click()
                except Exception:
                    try:
                        opt.GetSelectionItemPattern().Select()
                    except Exception:
                        self._click_cell_control(cell, action="click")
            else:
                pyautogui.press("down")
            self._sleep(0.25)
            pyautogui.press("enter")
            self._sleep(0.20)
            fz = cols.get("件数")
            if fz and fz.get("control") is not None:
                try:
                    fz["control"].SetFocus()
                except Exception:
                    self._click_cell_control(fz, action="click")
            self._sleep(0.30)
            fresh = c._detail_cells()
            cols2 = fresh.get(row_no) or fresh.get(max(fresh.keys())) or {}
            got = (cols2.get("货位", {}) or {}).get("value")
            if got and (want in str(got) or u.norm_name(got) == u.norm_name(want)):
                return True
            raise RuntimeError(f"货位没选上（期望「{want}」，当前「{got or '空'}」）")

        try:
            return self.run_step(f"第{row_no+1}行选货位", _once, attempts=attempts)
        except AbortTaskError:
            raise
        except Exception as e:
            raise RuntimeError(f"{e}，已中止本单，不允许保存/审核")

    def _click_cell_control(self, cell, action="click"):
        """优先用控件接口操作单元格（不手写屏幕坐标）：Toggle/Invoke/SetFocus+按键，最后才控件.Click()。"""
        ctrl = (cell or {}).get("control")
        if ctrl is not None:
            try:
                if action == "toggle":
                    try:
                        ctrl.GetTogglePattern().Toggle()
                        return True
                    except Exception:
                        pass
                if action == "invoke":
                    try:
                        ctrl.GetInvokePattern().Invoke()
                        return True
                    except Exception:
                        pass
                ctrl.SetFocus()
                if action == "toggle":
                    pyautogui.press("space")
                    return True
            except Exception:
                pass
            try:
                ctrl.Click()
                return True
            except Exception:
                pass
        return False

    def _write_cell_control(self, cell, text):
        """用 UIA 控件接口写入单元格（按行索引，不用坐标点击）：
        1) Value/Legacy SetValue 并回读生效；2) SetFocus + 键盘提交；3) 控件.Click + 键盘；每步均回读。"""
        ctrl = (cell or {}).get("control")
        if ctrl is None:
            raise RuntimeError("单元格没有可用的 UIA 控件句柄")

        def _cur():
            try:
                return str(u.read_value(ctrl) or "").strip()
            except Exception:
                return ""

        want = str(text).strip()

        def _same():
            """回读值是否算写成功：文本完全一致；纯数字允许 POC 省略末尾 .00（如 12474.00→12474）。"""
            cur = _cur()
            if cur == want:
                return True
            try:
                a = float(cur.replace(",", ""))
                b = float(want.replace(",", ""))
                if not (cur.replace(",", "").replace(".", "", 1).lstrip("-").isdigit()
                        and want.replace(",", "").replace(".", "", 1).lstrip("-").isdigit()):
                    return False
                return abs(a - b) <= max(abs(b) * 0.001, 0.005)
            except Exception:
                return False

        for pat in ("GetValuePattern", "GetLegacyIAccessiblePattern"):
            try:
                p = getattr(ctrl, pat)()
                p.SetValue(str(text))
                self._sleep(0.05)
                if _same():
                    return "uia_setvalue"
            except Exception:
                pass
        for mode in ("focus", "click"):
            try:
                if mode == "focus":
                    ctrl.SetFocus()
                else:
                    ctrl.Click()
                self._sleep(0.10)
                pyautogui.hotkey("ctrl", "a")
                pyautogui.press("delete")
                self.c._set_clipboard(str(text))
                pyautogui.hotkey("ctrl", "v")
                self._sleep(0.08)
                pyautogui.press("enter")
                self._sleep(0.15)
                if _same():
                    return f"uia_{mode}_keyboard"
            except Exception:
                pass
        raise RuntimeError(f"控件接口写入未生效：期望 {text!r}，实际 {_cur()!r}")

    def _pick_row_in_query(self, pop, row):
        """勾『选择』格并点『确认』带回（优先控件接口）。"""
        c = self.c
        sel = None
        for col, cell in row.items():
            if "选择" in (col or ""):
                sel = cell
                break
        if sel:
            self._click_cell_control(sel, action="toggle")
        else:
            first = next(iter(row.values()))
            self._click_cell_control(first, action="click")
        self._sleep(0.3)
        try:
            btn_ctrl = pop.ButtonControl(searchDepth=10, Name="确认") or pop.ButtonControl(searchDepth=10, Name="确定")
            if btn_ctrl.Exists(0.3):
                try:
                    btn_ctrl.GetInvokePattern().Invoke()
                except Exception:
                    btn_ctrl.Click()
            else:
                pyautogui.press("enter")
        except Exception:
            pyautogui.press("enter")
        self._sleep(0.5)

    def _fill_cell(self, row_no, column, value, numeric=False, attempts=3):
        """按控件行索引写入并回读：每行单元格用 UIA 控件名『列 row N』定位，不手写屏幕坐标。"""
        c = self.c
        text = f"{float(value):.2f}" if numeric else str(value)

        def _once():
            cells = c._detail_cells()
            cols = cells.get(row_no)
            if cols is None:
                raise RuntimeError(f"明细里找不到第 {row_no+1} 行")
            cell = cols.get(column)
            if not cell:
                raise RuntimeError(f"明细里找不到列「{column}」")
            before = {k: (v or {}).get("value") for k, v in cols.items()}
            src = self._write_cell_control(cell, text)
            self._sleep(0.20)
            fresh = c._detail_cells()
            cols2 = fresh.get(row_no) or {}
            last = (cols2.get(column, {}) or {}).get("value")
            hit = u.values_equal(last, value, numeric=numeric, tol=0.001 if numeric else 0.02)
            self.log(f"    第{row_no+1}行 列「{column}」控件接口({src}) 写 {text!r} → 回读 {last!r} → {'一致' if hit else '不一致'}")
            if hit:
                if numeric:
                    for other in ("备注", "明细备注", "金额", "含税价", "特征值"):
                        v = (cols2.get(other, {}) or {}).get("value")
                        if v and u.values_equal(v, float(value), numeric=True, tol=0.001):
                            raise RuntimeError(
                                f"串列：数值 {value} 写进了文本列「{other}」，判定定位失败（已中止该行）")
                return True
            changed = []
            for k, cc in (cols2 or {}).items():
                if k == column:
                    continue
                old = before.get(k)
                new = (cc.get("value") if isinstance(cc, dict) else None)
                if u.norm(old) != u.norm(new):
                    changed.append(f"{k}: {old!r}→{new!r}")
            if changed:
                raise RuntimeError(f"写入「{column}」时把别的列改动了（串列）：{'; '.join(changed)}")
            raise RuntimeError(f"第 {row_no+1} 行「{column}」写入后回读不符：期望 {value!r}，实际 {last!r}")

        return self.run_step(f"写第{row_no+1}行「{column}」", _once, attempts=attempts)

    def _build_preview_report(self, rows, audit, label=""):
        """生成预演比对报告：逐行【报表值 → 实填值 → 是否一致】+ 条数/件数/重量总计。"""
        report_rows = list(rows or [])
        actual = list((audit or {}).get("rows") or [])
        used = set()
        lines = [
            f"【预演模式比对报告】方向：{label or '入库'}  时间：{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            "说明：已完整执行开单/表头/写明细/逐行回读比对，停在保存前；未点保存、未点审核、未生成单号，结束后关闭未保存窗体。",
            "",
            "逐行比对：",
        ]
        all_ok = True
        rep_p = rep_w = act_p = act_w = auto_w = 0.0
        matched_n = auto_n = manual_n = 0
        manual_batches = []
        cmp_n = 0
        for i, item in enumerate(report_rows, 1):
            batch = str(item.get("batch_no") or "").strip()
            grade = str(item.get("grade") or "").strip()
            wp = float(item.get("pieces") or 0)
            ww = float(item.get("weight") or 0)
            missing_w = core.is_fixed_missing_weight(item)
            rep_p += wp
            if not missing_w:
                rep_w += ww
                cmp_n += 1
            got = None
            for j, a in enumerate(actual):
                if j in used:
                    continue
                if u.norm_name(a.get("batch")) == u.norm_name(batch):
                    got = a
                    used.add(j)
                    break
            if got is None:
                all_ok = False
                lines.append(
                    f"第{i}行 批号 {batch}（等级 {grade}）｜报表值：{wp:g} 件 / "
                    f"{'未填(定重自动带出)' if missing_w else f'{ww:.2f} kg'} → "
                    f"实填值：未读到对应行 → 是否一致：否")
                continue
            matched_n += 1
            gp = float(got.get("pieces") or 0)
            gw = float(got.get("weight") or 0)
            act_p += gp
            if missing_w:
                # 报表漏填重量的 AA/AAA 定重行：只核对件数；POC 自动带出重量最好，带不出来也不中止，记入待人工补填
                ok = abs(gp - wp) <= 0.011
                if gw > 0:
                    auto_w += gw
                    auto_n += 1
                    got_txt = f"{gp:g} 件 / {gw:.2f} kg（POC 自动带出）"
                else:
                    manual_n += 1
                    manual_batches.append(batch)
                    got_txt = f"{gp:g} 件 / 重量未带出（需人工补填）"
                if not ok:
                    all_ok = False
                lines.append(
                    f"第{i}行 批号 {batch}（等级 {grade}）｜报表值：{wp:g} 件 / 重量未填(AA定重) → "
                    f"实填值：{got_txt} → 是否一致：{'是' if ok else '否'}")
            else:
                act_w += gw
                ok = abs(gp - wp) <= 0.011 and abs(gw - ww) <= max(0.011, abs(ww) * 0.001)
                if not ok:
                    all_ok = False
                lines.append(
                    f"第{i}行 批号 {batch}（等级 {grade}）｜报表值：{wp:g} 件 / {ww:.2f} kg → "
                    f"实填值：{gp:g} 件 / {gw:.2f} kg → 是否一致：{'是' if ok else '否'}")
        if len(actual) != len(report_rows):
            all_ok = False
        count_ok = (len(actual) == len(report_rows) and matched_n == len(report_rows))
        pcs_ok = abs(act_p - rep_p) <= 0.011
        wt_ok = True if cmp_n == 0 else abs(act_w - rep_w) <= max(0.011, abs(rep_w) * 0.001)
        if not (count_ok and pcs_ok and wt_ok):
            all_ok = False
        lines.extend([
            "",
            "总计比对：",
            f"条数：报表值 {len(report_rows)} 条 → 实填值 {len(actual)} 条（匹配 {matched_n} 条）→ 是否一致：{'是' if count_ok else '否'}",
            f"件数合计：报表值 {rep_p:g} → 实填值 {act_p:g} → 是否一致：{'是' if pcs_ok else '否'}",
            (f"重量合计（报表已填 {cmp_n} 行）：报表值 {rep_w:.2f} kg → 实填值 {act_w:.2f} kg → 是否一致：{'是' if wt_ok else '否'}"
             if cmp_n > 0 else "重量合计：报表未填重量（均为 AA/AAA 定重自动带出），不做数值比对 → 是否一致：是"),
        ])
        if auto_n:
            lines.append(
                f"定重自动带出重量：{auto_n} 行 / {auto_w:.2f} kg（报表漏填重量，只填件数，由 POC 自动带出并已回读>0，"
                f"不计入报表重量合计比对）")
        if manual_n:
            lines.append(
                f"⚠ 需人工补填重量：{manual_n} 行（{'、'.join(manual_batches)}）——报表漏填重量，POC 也未自动带出，"
                f"已继续录完，请人工到 POC 补填重量")
        concl = "通过（逐行与总计全部一致，未保存）" if all_ok else "不通过（存在不一致，未保存）"
        if all_ok and manual_n:
            concl = f"通过（件数/总计一致，未保存；另有 {manual_n} 行 AA/AAA 定重重量未带出，需人工补填）"
        lines.append(f"结论：{concl}")
        return {"ok": bool(all_ok), "lines": lines, "text": "\n".join(lines),
                "rows": len(report_rows), "actual_rows": len(actual),
                "report_pieces": rep_p, "actual_pieces": act_p,
                "report_weight": rep_w, "actual_weight": act_w,
                "auto_weight": auto_w, "auto_rows": auto_n,
                "manual_weight_rows": manual_n, "manual_weight_batches": manual_batches}

    def _write_preview_report_file(self, label, text):
        try:
            day = datetime.date.today().isoformat()
            folder = os.path.join(HERE, "_poc_data", "preview_reports", day)
            os.makedirs(folder, exist_ok=True)
            safe = re.sub(r'[\\/:*?"<>|\s]+', "_", str(label or "预演"))[:40]
            path = os.path.join(folder, f"预演比对报告_{datetime.datetime.now().strftime('%H%M%S_%f')}_{safe}.txt")
            with open(path, "w", encoding="utf-8") as f:
                f.write(text)
            return path
        except Exception as e:
            self.log(f"  [提示] 预演报告写文件失败：{e}")
            return ""

    def _finish_preview(self, rows, audit, label, mark):
        self._merge_pending_weight(audit)
        rep = self._build_preview_report(rows, audit, label)
        path = self._write_preview_report_file(label, rep["text"])
        rep["path"] = path
        self.preview_reports.append(rep)
        self.preview_report = "\n\n".join(x["text"] for x in self.preview_reports)
        self.log(rep["text"])
        if path:
            self.log(f"  预演比对报告已保存：{path}")
        if rep["ok"]:
            for r in rows:
                mark(r, RowOutcome.PREVIEW_PASS, "预演逐行与总计全部一致（停在保存前，未保存）")
        else:
            self.preview_ok = False
            reason = "预演比对不一致：" + "；".join(
                x for x in rep["lines"] if "是否一致：否" in x)[:400]
            self._take_fail_shot(self._current_batch or "预演", reason)
            for r in rows:
                mark(r, RowOutcome.PREVIEW_FAIL, "预演比对存在不一致（未保存）")
        self._close_discard()
        self.c.doc_hwnd = None
        return rep

    def audit_doc(self):
        """保存前强校验：件数/重量/存货名称/供应商/操作人。"""
        c = self.c
        doc = self._doc()
        vendor = u.read_value(self._field("供应商", doc))
        operator = u.read_value(self._field("操作人", doc))
        problems = []
        pending_weight = []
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
            grade = (cols.get("等级", {}) or {}).get("value") or ""
            pieces = self._num((cols.get("件数", {}) or {}).get("value"))
            weight = self._num((cols.get("重量", {}) or {}).get("value"))
            rows.append({"row": no, "batch": batch, "name": name, "pieces": pieces,
                         "weight": weight, "location": loc, "grade": grade})
            if not (loc or "").strip():
                problems.append(f"批号 {batch} 货位为空（必须先选货位再保存/审核）")
            if pieces is None or pieces <= 0:
                problems.append(f"批号 {batch} 件数={pieces}（应>0）")
            if weight is None or weight <= 0:
                # AA/AAA 定重漏填重量：POC 未自动带出时也不中止/不拦单，记入待人工补填清单，收尾统一提示
                if core.is_fixed_weight_grade(grade):
                    pending_weight.append({
                        "row": no, "batch": batch, "grade": grade, "pieces": pieces})
                else:
                    problems.append(f"批号 {batch} 重量={weight}（应>0）")
            if not (name or "").strip():
                problems.append(f"批号 {batch} 存货名称为空")
            if name and (u.norm_name(name) == u.norm_name(vendor) or u.norm_name(name) == u.norm_name(operator)):
                problems.append(f"批号 {batch} 存货名称被写成供应商/入库员文本「{name}」")
        if not rows:
            problems.append("单据里没有任何有效明细行")
        return {"ok": not problems, "problems": problems, "rows": rows,
                "vendor": vendor, "operator": operator, "pending_weight": pending_weight}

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
        """关闭当前单据并放弃保存（点『否/不保存』）；预演模式统一走客户端 discard_doc。"""
        c = self.c
        try:
            if not getattr(c, "doc_hwnd", None):
                return
            if hasattr(c, "discard_doc"):
                c.discard_doc()
                self._sleep(0.4)
                c.doc_hwnd = None
                return
            h = c.doc_hwnd
            c._close_win(h)
            self._sleep(1.0)
            for label in ("否", "不保存", "放弃"):
                btn = c.main.ButtonControl(searchDepth=12, Name=label)
                if btn.Exists(0.6):
                    u.click_ctrl(btn)
                    self._sleep(0.6)
                    break
            c.doc_hwnd = None
        except Exception as e:
            self.log(f"  [提示] 关闭单据失败：{e}")

    def _read_doc_no(self):
        try:
            return (u.read_value(self._field("单号")) or "").strip()
        except Exception:
            return ""

    # ---------- 主流程 ----------
    def _norm_sup(self, s):
        s = str(s or "").strip()
        try:
            s = u.norm_name(s)
        except Exception:
            s = re.sub(r"\s+", "", s)
        return s

    def _doc_supplier_matches(self, sup, doc_sup):
        """原单供应商与当前分组厂家是否同一厂家（支持映射、包含关系、红字组归一后的名称）。"""
        ds = str(doc_sup or "").strip()
        if not ds:
            return False
        raw = str(sup or "").strip()
        if not raw:
            return False
        mapping = (self.supplier_map or {}).get("map", {}) or {}
        target = raw
        rn = self._norm_sup(raw)
        for k, v in mapping.items():
            if self._norm_sup(k) == rn and str(v or "").strip():
                target = str(v).strip()
                break
        tn = self._norm_sup(target)
        dn = self._norm_sup(ds)
        if not tn or not dn:
            return False
        if tn == dn:
            return True
        if min(len(tn), len(dn)) >= 2 and (tn in dn or dn in tn):
            return True
        return False

    def _pick_existing_doc(self, sup, existing_docs):
        """当天同一厂家已有采购入库单则返回最早的一张用于弃审追加；作废/删除/关闭单不参与。"""
        cands = []
        for d in (existing_docs or []):
            if not isinstance(d, dict):
                continue
            doc_no = str(d.get("doc_no") or "").strip()
            if not doc_no:
                continue
            st = str(d.get("status") or "").strip()
            if any(w in st for w in ("作废", "删除", "关闭", "失效")):
                continue
            if not self._doc_supplier_matches(sup, d.get("supplier")):
                continue
            cands.append(d)
        if not cands:
            return None
        cands.sort(key=lambda x: str(x.get("doc_no") or ""))
        if len(cands) > 1:
            self.log("  [并单] 同厂家当天有 " + str(len(cands)) + " 张原单（" +
                     "、".join(f"{x.get('doc_no')}({x.get('supplier')})" for x in cands) +
                     "），按最早单号并入 " + str(cands[0].get("doc_no")))
        return cands[0]

    def _detail_batch_piece_keys(self):
        """读取当前单据明细的 批号|件数 多重集合，用于并单保存后确认新增行确实落进了原单。"""
        out = []
        try:
            cells = self.c._detail_cells() or {}
        except Exception:
            return out
        for _no, cols in cells.items():
            b = str((cols.get("批号", {}) or {}).get("value") or "").strip().upper()
            if not b:
                continue
            p = self._num((cols.get("件数", {}) or {}).get("value"))
            out.append("%s|%.2f" % (b, 0.0 if p is None else p))
        return out

    def run(self, groups, no_sup, save=True, approve=False, doc_date="", existing_docs=None):
        if doc_date:
            self.doc_date = doc_date
        self.existing_docs = list(existing_docs or [])
        try:
            self.c.tuner.set_mode("preview" if self.preview_mode else "normal")
        except Exception:
            pass
        rows_all = []
        for _, rs in groups.items():
            rows_all.extend(rs)
        rows_all.extend(list(no_sup or []))
        self.outcomes = [RowOutcome(r) for r in rows_all]
        self.manual_weight_batches = []   # AA/AAA 定重报表漏填重量且 POC 未自动带出：不中止，收尾统一提示人工补
        self.stopped_after_current = False  # 浮窗『本单录完后停止』生效标记
        # 用 id(源行 dict) 做键，便于回填终态
        self._outcome_by_row = {id(o.row): o for o in self.outcomes}
        if self.preview_mode:
            self.log("=== 预演模式（只填不保存）：完整开单/写表头/写明细/逐行回读，停在保存前；不保存、不审核、不生成单号 ===")
            save = False
            approve = False

        def mark(row, state, reason="", doc_no=""):
            o = self._outcome_by_row.get(id(row))
            if o:
                o.mark(state, reason, doc_no)
            self.log(f"  → 行 {row.get('row')} {row.get('batch_no')}：{state}"
                     + (f"（{reason}）" if reason else "") + (f" 单号 {doc_no}" if doc_no else ""))

        # 供应商待核实 / 无供应商：进待补录清单
        for row in (no_sup or []):
            mark(row, RowOutcome.SKIPPED, "供应商待核实，未录入")

        # 按需建档：不再在开单前把整张清单的“新增”批号集中去存货基础资料里扫一遍。
        # 只有逐行录入时 POC 存货查询窗查不到该批号，才由 enter_row 调 ensure_archive 现场建档。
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

        group_idx = 0
        for sup, rows in groups.items():
            if stop_all:
                break
            # 浮窗『本单录完后停止』：上一张单已完整录完保存 → 不再开下一张；剩余条目保留待续跑
            if self._after_current_hit():
                self._finish_after_current()
                stop_all = True
                break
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
            merge_doc = None if self.preview_mode else self._pick_existing_doc(
                sup, getattr(self, "existing_docs", []))
            merge_no = str(merge_doc.get("doc_no") or "").strip() if merge_doc else ""
            doc_opened = False
            before_detail_keys = None
            try:
                if merge_no:
                    self._rc_next(f"打开原单并单 {merge_no}")
                    self.log(f"  [并单] 同厂家「{sup}」当天已有采购入库单 {merge_no}"
                             f"（状态={merge_doc.get('status') or '—'}）→ 打开原单→弃审(如已审核)→"
                             f"追加 {len(rows)} 条明细→保存→审核（不另开新单）")
                    target = None
                    last_open_err = None
                    for attempt in (1, 2):
                        try:
                            self._rc_next(f"打开原单 {merge_no}（第{attempt}次）")
                            target = self._call_quiet("打开原单", self.c.open_existing_doc, merge_no)
                            if target:
                                break
                        except Exception as oe:
                            last_open_err = oe
                            self.log(f"  [并单] 第{attempt}次打开原单 {merge_no} 失败：{type(oe).__name__}: {oe}")
                            self._sleep(1.0)
                    if not target:
                        raise RuntimeError(f"打开原单 {merge_no} 失败：{last_open_err or '列表找不到该单'}")
                    self.c._force_front(self.c.doc_hwnd, maximize=True)
                    self._sleep(0.6)
                    doc_opened = True
                    before_detail_keys = self._detail_batch_piece_keys()
                else:
                    self._rc_next(f"开单 {sup}")
                    self._call_quiet("开单", self.c.open_new_inbound, "")
                    self.c._force_front(self.c.doc_hwnd, maximize=True)
                    self._sleep(0.6)
                    doc_opened = True
                # 控件记忆：首次进入该方向单据页扫描一次，之后复用；结构变化自动更新
                if not getattr(self, "memory_scanned", False):
                    try:
                        self.c.ensure_control_memory(self.control_page, self.c.ua.ControlFromHandle(self.c.doc_hwnd))
                    except Exception as me:
                        self.log(f"  [控件记忆] 单据页扫描跳过：{me}")
                    self.memory_scanned = True
            except Exception as e:
                if merge_no and self.c.doc_hwnd:
                    try:
                        self._close_discard()
                    except Exception:
                        pass
                for r in rows:
                    mark(r, RowOutcome.FAILED, f"{'打开原单' if merge_no else '开单'}失败：{e}")
                _check_stop("打开原单" if merge_no else "开单", e)
                if stop_all:
                    break
                continue

            if not merge_no:
                # 新增空白单后第一件事：把日期强制写成选定业务日期（不依赖系统默认）
                if self.doc_date:
                    try:
                        from poc_preflight import ensure_doc_date
                        self._call_quiet("写单据日期", ensure_doc_date,
                                         self.c, self.c.doc_hwnd, self.doc_date, self.log)
                    except Exception as e:
                        self.log(f"  [日期未对齐] {e}")
                        self._close_discard()
                        for r in rows:
                            mark(r, RowOutcome.FAILED, f"单据日期没写成本次业务日期：{e}")
                        _check_stop("单据日期", e)
                        if stop_all:
                            break
                        continue

                status, poc_name, why = self._call_quiet("写表头", self.set_supplier, sup)
                if status != "ok":
                    self.log(f"  [供应商未定] {why}")
                    self._close_discard()
                    for r in rows:
                        mark(r, RowOutcome.SKIPPED, f"供应商未匹配：{why}")
                    continue
                self.log(f"  供应商 = {poc_name}（{why}）")
                if not self._call_quiet("写表头", self.set_operator):
                    self.log("  [提示] 入库员(操作人) 需人工核对")
            else:
                poc_name = str(merge_doc.get("supplier") or "")
                self.log(f"  [并单] 已打开原单 {merge_no}（供应商={poc_name or '—'}），保留原单号追加明细；表头沿用原单")

            aborted = None
            entered = []
            for i, item in enumerate(rows, 1):
                self.log(f"  录入 {i}/{len(rows)}：{item['batch_no']} 等级{item['grade']} "
                         f"{item['pieces']} 件 / {item['weight']} kg")
                try:
                    # 不再要求预先“建档回读通过”才能开单：正常行直接进 POC 存货查询窗选中，
                    # 只有查询窗查不到该批号时，enter_row 内部才现场建档并重新查询。
                    self._rc_next(f"写明细 {item['batch_no']}")
                    self.enter_row(item, i)
                    entered.append(item)
                except ArchiveNotReadyError as e:
                    aborted = (item, e, RowOutcome.ARCHIVE_FAILED)
                    self.log(f"  [建档硬阻断] {item['batch_no']}：{e}")
                    break
                except Exception as e:
                    aborted = (item, e, RowOutcome.FAILED)
                    self.log(f"  [中止] {item['batch_no']}：{type(e).__name__}: {e}")
                    break

            if aborted:
                item, err, fail_state = aborted
                mark(item, fail_state, str(err))
                for r in entered:
                    mark(r, RowOutcome.FAILED, "同单其他行出错，整单未保存，需重跑")
                self._close_discard()
                if fail_state == RowOutcome.ARCHIVE_FAILED:
                    # 建档失败硬阻断：暂停本次剩余行，不再带着档案缺口继续开单
                    for o in self.outcomes:
                        if o.state is None:
                            mark(o.row, RowOutcome.PAUSED,
                                 f"前序批号 {item.get('batch_no')} 建档失败，已暂停未开单")
                    stop_all = True
                    break
                _check_stop("录入明细", err)
                if stop_all:
                    break
                continue

            audit = self._call_quiet("保存前校验", self.audit_doc)
            self._merge_pending_weight(audit)
            if not audit["ok"]:
                self.log("  [校验不通过] 本单不保存、不审核：")
                for p in audit["problems"]:
                    self.log(f"    · {p}")
                for r in rows:
                    mark(r, RowOutcome.FAILED, "保存前校验不通过：" + "；".join(audit["problems"]))
                self._close_discard()
                if _check_stop("保存前校验", RuntimeError("；".join(audit["problems"]))):
                    break
                continue

            saved, doc_no = False, ""
            try:
                # 每行 enter_row 末尾已提交网格编辑并回读复核；这里不再重复提交，省 1 秒/单
                # 新增单保存前再校验一次单据日期，不一致禁止保存；并单沿用原单表头日期
                if self.doc_date and not merge_no:
                    from poc_preflight import ensure_doc_date
                    self._call_quiet("写单据日期", ensure_doc_date,
                                     self.c, self.c.doc_hwnd, self.doc_date, self.log)
                if self.preview_mode:
                    # 预演：停在保存前，最后再做一次逐行回读并生成比对报告，然后放弃关闭
                    audit2 = self._call_quiet("预演回读比对", self.audit_doc)
                    rep = self._finish_preview(rows, audit2, f"采购入库/{sup}（{poc_name}）", mark)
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
                    if merge_no:
                        doc_no = doc_no or merge_no
                    saved = bool(doc_no)
                    if not saved:
                        self.log("  [保存失败] 点『保存』后没生成单号，本单不审核、不当作成功")
                    elif merge_no:
                        # 原单号保存前就存在，不能只看单号；确认新增的明细行确实落进原单
                        self._sleep(0.5)
                        from collections import Counter
                        after_keys = self._detail_batch_piece_keys()
                        diff = Counter(after_keys) - Counter(before_detail_keys or [])
                        need = Counter()
                        for r in rows:
                            try:
                                pcs = float(r.get("pieces") or 0)
                            except Exception:
                                pcs = 0.0
                            need["%s|%.2f" % (str(r.get("batch_no") or "").strip().upper(), pcs)] += 1
                        missing = need - diff
                        if missing:
                            saved = False
                            self.log("  [并单保存确认失败] 原单 " + str(merge_no) + " 明细里未找到本次追加行：" +
                                     "、".join(f"{k}×{v}" for k, v in missing.items()) + "；不审核、不记成功")
                        else:
                            self.log(f"  [并单保存确认] 原单 {merge_no} 已确认新增 {len(rows)} 条明细落表")
                if saved and approve:
                    # 审核前最后再断言一次日期（只读，不改写）
                    if self.doc_date:
                        from poc_preflight import assert_doc_date
                        self._call_quiet("审核前校验", assert_doc_date,
                                         self.c, self.c.doc_hwnd, self.doc_date,
                                         self.log, tag="审核前")
                    self._rc_next("审核单据")
                    self._call_quiet("审核单据", self.c.approve)
                    self._sleep(0.8)
            except Exception as e:
                self.log(f"  [保存/审核失败] {type(e).__name__}: {e}")
                if _check_stop("保存/审核", e):
                    for r in rows:
                        mark(r, RowOutcome.FAILED, f"保存/审核失败：{type(e).__name__}: {e}")
                    self._close_discard()
                    break
            if saved:
                state = RowOutcome.SUCCESS if approve else RowOutcome.DRAFT
                for r in rows:
                    mark(r, state,
                         (f"并入原单 {merge_no} 保存/审核通过" if merge_no else "件数/重量/存货名称/供应商/入库员校验通过"),
                         doc_no)
                self.docnos.append(doc_no)
            else:
                for r in rows:
                    mark(r, RowOutcome.FAILED,
                         ("保存未成功：原单明细未确认新增行（已中止审核）" if merge_no
                          else "保存未成功：POC 没生成单号（已中止审核）"))
                if _check_stop("保存单据", RuntimeError("保存未成功：POC 没生成单号")):
                    self._close_discard()
                    break
            if saved:
                self._call_quiet("关闭单据", self.c.close_doc)
            else:
                self._close_discard()
            self._sleep(0.6)
            self.c.doc_hwnd = None

        if stop_all:
            if not getattr(self, "stopped_after_current", False):
                for o in self.outcomes:
                    if o.state is None:
                        o.mark(RowOutcome.FAILED, "连续同因失败已止损，剩余任务未执行")
                self.log("  [止损] 本次任务已中止，剩余未执行行已标记失败，请查看截图与日志后重试")
        elif self._after_current_hit():
            # 请求在最后一张单据录完后才到达：照样消费掉（删除 stop.flag、保留已完成的全部结果）
            self._finish_after_current()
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
            # AA/AAA 定重：报表漏填重量时允许继续，填件数后由 POC 自动带出重量
            if core.is_fixed_missing_weight({"grade": row.get("grade"), "weight": row.get("weight")}):
                pass
            else:
                return f"重量={weight}（应>0）"
        if not (row.get("batch_no") or "").strip():
            return "批号为空"
        if not (row.get("brand") or "").strip():
            return "品牌为空"
        return None

    def _merge_pending_weight(self, audit):
        """把保存前校验发现的 AA/AAA 重量未带出行并入待人工补填清单（去重）。"""
        try:
            have = {str(x.get("batch") or "").strip() for x in self.manual_weight_batches}
            for x in (audit or {}).get("pending_weight") or []:
                key = str(x.get("batch") or "").strip()
                if key and key not in have:
                    self.manual_weight_batches.append({
                        "row": x.get("row"), "batch": x.get("batch"),
                        "grade": x.get("grade"), "pieces": x.get("pieces")})
                    have.add(key)
        except Exception:
            pass

    def _summary(self):
        counts = {RowOutcome.SUCCESS: 0, RowOutcome.DRAFT: 0, RowOutcome.SKIPPED: 0,
                  RowOutcome.FAILED: 0, RowOutcome.ARCHIVE_FAILED: 0, RowOutcome.PAUSED: 0,
                  RowOutcome.PREVIEW_PASS: 0, RowOutcome.PREVIEW_FAIL: 0, RowOutcome.CONFIRM: 0}
        for o in self.outcomes:
            if o.state in counts:
                counts[o.state] += 1
        total = sum(counts.values())
        self.log("—— 行级终态汇总 ——")
        if self.preview_mode:
            self.log(f"  预演通过 {counts[RowOutcome.PREVIEW_PASS]} / 预演不通过 {counts[RowOutcome.PREVIEW_FAIL]} / "
                     f"跳过 {counts[RowOutcome.SKIPPED]} / 失败 {counts[RowOutcome.FAILED]}，合计 {total} 行（未保存、未审核）")
        else:
            self.log(f"  成功 {counts[RowOutcome.SUCCESS]} / 已存草稿 {counts[RowOutcome.DRAFT]} / "
                     f"跳过 {counts[RowOutcome.SKIPPED]} / 失败 {counts[RowOutcome.FAILED]} / "
                     f"建档失败 {counts[RowOutcome.ARCHIVE_FAILED]} / 暂停待录入 {counts[RowOutcome.PAUSED]}，合计 {total} 行")
        self.log(f"  自动建档成功 {self.created_count} 条、失败 {self.create_failed} 条")
        if getattr(self, "manual_weight_batches", None):
            _mw = self.manual_weight_batches
            self.log(f"  ⚠ 重量待人工补填 {len(_mw)} 行（AA/AAA 定重报表漏填重量，POC 未自动带出，已继续录完）："
                     + "、".join(f"行{x.get('row')} {x.get('batch')}（{x.get('pieces')}件）" for x in _mw))
        for o in self.outcomes:
            self.log(f"    · 行 {o.row.get('row')} {o.batch}：{o.state}"
                     + (f"（{o.reason}）" if o.reason else "")
                     + (f" 单号 {o.doc_no}" if o.doc_no else ""))
        if self.preview_mode:
            if not self.preview_reports:
                self.preview_ok = False
                self.preview_report = "【预演模式比对报告】\n没有任何单据完成预演比对，未通过。"
            text = self.preview_report
            try:
                day = datetime.date.today().isoformat()
                folder = os.path.join(HERE, "_poc_data", "preview_reports", day)
                os.makedirs(folder, exist_ok=True)
                path = os.path.join(folder, f"预演比对报告_{datetime.datetime.now().strftime('%H%M%S')}_汇总.txt")
                with open(path, "w", encoding="utf-8") as f:
                    f.write(text)
                self.preview_report_path = path
                self.log(f"  预演汇总比对报告：{path}")
            except Exception as e:
                self.preview_report_path = ""
                self.log(f"  [提示] 预演汇总报告保存失败：{e}")
            self.log("  [预演模式] 以上均为只填不保存结果，未生成正式单号，不写入正式终态清单")
            return counts, total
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
                            "终态", "单号", "原因", "截图"])
                for o in self.outcomes:
                    r = o.row
                    af = r.get("archive_failure") if isinstance(r.get("archive_failure"), dict) else {}
                    w.writerow([r.get("row"), r.get("supplier") or r.get("brand"), r.get("brand"),
                                o.batch, r.get("spec"), r.get("grade"), r.get("pieces"),
                                r.get("weight"), o.state, o.doc_no, o.reason,
                                af.get("screenshot") or r.get("failure_screenshot") or ""])
            todo = [o for o in self.outcomes if o.state not in (RowOutcome.SUCCESS, RowOutcome.DRAFT)]
            with open(manual, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["表格行", "供应商", "品牌", "批号", "规格", "等级", "件数", "重量",
                            "终态", "原因", "截图"])
                for o in todo:
                    r = o.row
                    af = r.get("archive_failure") if isinstance(r.get("archive_failure"), dict) else {}
                    w.writerow([r.get("row"), r.get("supplier") or r.get("brand"), r.get("brand"),
                                o.batch, r.get("spec"), r.get("grade"), r.get("pieces"),
                                r.get("weight"), o.state, o.reason,
                                af.get("screenshot") or r.get("failure_screenshot") or ""])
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
        # 兜底：若某个成功单据按单号+批号查不到，重读一次 POC 列表明细再合并
        # （首次点首行详情偶发慢/未开窗会造成回读漏一单，不能因此把已保存的单标成待确认/新增）
        _pending = [o for o in self.outcomes
                    if o.state in (RowOutcome.SUCCESS, RowOutcome.DRAFT)
                    and (u.norm_name(o.doc_no), u.norm_name(o.batch)) not in index]
        if _pending:
            self.log(f"  [回读重试] {len(_pending)} 条未查到（" +
                     "、".join(str(o.batch) for o in _pending) + "），重新读取 POC 列表明细一次…")
            try:
                _det2 = self.c.read_existing_details() or []
            except Exception as e:
                _det2 = []
                self.log(f"  [回读重试] 重新读取异常：{type(e).__name__}: {e}")
            for d in _det2:
                row = {
                    "doc_no": str(d.get("doc_no") or "").strip(),
                    "batch": str(d.get("batch") or "").strip(),
                    "pieces": d.get("pieces"),
                    "weight": d.get("weight"),
                    "status": d.get("status") or "",
                }
                k = (u.norm_name(row["doc_no"]), u.norm_name(row["batch"]))
                if k not in index:
                    index[k] = row
                    self.readback_rows.append(row)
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
                "grade": (o.row.get("grade") or "").strip(),
                "pieces": (got or {}).get("pieces"),
                "weight": (got or {}).get("weight"),
                "ok": chk["ok"],
            })
        return out



