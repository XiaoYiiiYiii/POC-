# -*- coding: utf-8 -*-
"""录入前预检：关掉残留单据窗 + 把列表查询日期对齐到助手选定的业务日期 + 单据日期强校验。

为什么需要：
* POC 的列表查询区日期区间（SDate/EDate）会停在上一次用过的日期，新增单据的日期也跟系统/残留值走，
  跨天第一次录入时很容易把当天数据录进前一天，或把前一天的单据当成当天比对数据（件差/多余全错）；
* 上次没关的单据窗（停在编辑态）会挡住后续点击，半填内容还会被静默丢弃。

本模块只做三件事，全部按控件 AutomationId / 名称定位，不用屏幕坐标：
1. close_open_docs  枚举并关闭所有单据编辑子窗，关之前把已填内容写日志（或导出残留清单）；
2. set_list_date    把列表查询区 起(SDate)/止(EDate) 都写成目标日期，点查询，回读确认；
3. ensure_doc_date  把单据『日期』(tDate) 写成目标日期并回读断言，保存/审核前再断言一次。
"""
import csv
import os
import re
import time

import pyautogui
import uiautomation as ua

HERE = os.path.dirname(os.path.abspath(__file__))

# 单据编辑窗标题（只关这些子窗，不动 POC 主程序和列表页签）
DOC_TITLES = ("原料入库", "原料入库-其他", "原料出库-其他", "领用出库", "原料出库", "原料入库-补入")

DATE_IDS = {"start": "SDate", "end": "EDate"}


def parse_date(text, today=None):
    """把「12月15日」「2026-12-15」「2026/12/15」统一成 YYYY-MM-DD；解析不了返回 ""。"""
    import datetime as _dt
    s = str(text or "").strip()
    today = today or _dt.date.today()
    m = re.search(r"(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})", s)
    if m:
        try:
            return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            return ""
    m = re.search(r"(\d{1,2})\s*月\s*(\d{1,2})\s*日?", s)
    if m:
        mo, da = int(m.group(1)), int(m.group(2))
        # 跨年保护：「12月31日」在 1 月 1 日看属于上一年（2026-12-31），
        # 「1月2日」只能是最近已经过去的 2026-01-02（旧模板），不能当未来页签；
        # 无年份的页签一律取不晚于今天的最近一次日期。
        try:
            d = _dt.date(today.year, mo, da)
        except ValueError:
            return ""
        if d > today:
            try:
                d = _dt.date(today.year - 1, mo, da)
            except ValueError:
                return ""
        return d.isoformat()
    return ""


def fmt_cn(text):
    """把「2026-12-20」「2026/12/20」之类转成提示用的「12月20日」；解析不了原样返回。"""
    d = parse_date(text)
    if d:
        return f"{int(d[5:7])}月{int(d[8:10])}日"
    s = str(text or "").strip()
    return s or "未知日期"


def fmt_range(start_raw, end_raw):
    """把起/止日期原文格式化成提示文本：一致→「12月20日」；不同→「12月19日~12月20日」；
    某端为空明确写出来（如「起空/止12月20日」），便于日志看出到底哪端没对上。"""
    s_iso, e_iso = parse_date(start_raw), parse_date(end_raw)
    s_cn, e_cn = fmt_cn(start_raw), fmt_cn(end_raw)
    if s_iso and e_iso and s_iso == e_iso:
        return s_cn
    if not s_iso and not e_iso:
        return "空"
    if not s_iso:
        return f"起空/止{e_cn}"
    if not e_iso:
        return f"起{s_cn}/止空"
    return f"{s_cn}~{e_cn}"


def read_pane_value(ctrl):
    """DevExpress DateEdit 是 PaneControl，值在 Name 上；普通 Edit 走 ValuePattern。"""
    if ctrl is None:
        return ""
    try:
        v = ctrl.GetValuePattern().Value
        if v:
            return str(v).strip()
    except Exception:
        pass
    try:
        return str(ctrl.Name or "").strip()
    except Exception:
        return ""


def doc_date_of(doc_no):
    """从单号里取业务日期：20IW202612140040 → 2026-12-14。取不到返回 ""。"""
    m = re.search(r"(20\d{2})(\d{2})(\d{2})", str(doc_no or ""))
    if not m:
        return ""
    try:
        import datetime as _dt
        return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
    except ValueError:
        return ""


def write_date_pane(client, ctrl, want, label=""):
    """点进日期框 → 全选 → 粘贴整串日期 → 回车提交；返回回读值。

    实测：这类掩码日期框（DevExpress DateEdit）逐位键入会把年月日段填乱（Name 变成
    '1215-12-15' 这种拼接串），必须整串粘贴 + 回车才干净。回读的 Name 偶尔滞后，
    调用方应同时用查询结果（单号日期）复核。
    """
    box = ctrl.BoundingRectangle
    cx, cy = box.xcenter(), box.ycenter()
    pyautogui.click(cx, cy)
    time.sleep(0.3)
    pyautogui.hotkey("ctrl", "a")
    time.sleep(0.1)
    pyautogui.press("delete")
    time.sleep(0.05)
    client._set_clipboard(str(want))
    pyautogui.hotkey("ctrl", "v")
    time.sleep(0.25)
    pyautogui.press("enter")
    time.sleep(0.5)
    try:
        ctrl.Refresh()
    except Exception:
        pass
    return read_pane_value(ctrl)


def read_list_date_controls(client, list_name):
    """读 POC 某列表查询区 SDate/EDate 当前显示值。列表打不开返回 None。

    返回 {"start": 原文, "end": 原文, "iso_start": "YYYY-MM-DD"|"", "iso_end": ...}
    """
    child = client._find_mdi_child(list_name)
    if child is None:
        child = getattr(client, "main", None)
    if child is None:
        return None
    out = {}
    for key, aid in DATE_IDS.items():
        try:
            ctrl = child.Control(searchDepth=12, AutomationId=aid)
            out[key] = read_pane_value(ctrl) if ctrl.Exists(0.5) else ""
        except Exception:
            out[key] = ""
    out["iso_start"] = parse_date(out.get("start") or "")
    out["iso_end"] = parse_date(out.get("end") or "")
    return out


def _list_rows_and_dates(client, list_name):
    """读列表当前单据行及单号里的业务日期集合。"""
    try:
        rows = client._list_doc_rows(list_name)
    except Exception:
        rows = []
    dates = {doc_date_of(r.get("doc_no")) for r in (rows or [])} - {""}
    return (rows or []), dates


def _activate_main(client):
    """把 POC 主窗口激活到前台（不要对 MDI 子窗 SetForegroundWindow，子窗不是顶层窗，抢不到焦点）。"""
    try:
        main = getattr(client, "main", None)
        hwnd = int(getattr(main, "NativeWindowHandle", 0) or 0)
    except Exception:
        hwnd = 0
    if hwnd:
        try:
            client._force_front(hwnd, maximize=True)
        except Exception:
            try:
                pyautogui.getActiveWindow  # noqa
            except Exception:
                pass
    return hwnd


def _find_list_child(client, list_name):
    """只找真正的列表子窗；找不到返回 None（绝不回退到主窗，避免把“列表没打开”误判成日期不一致）。"""
    return (getattr(client, "_find_mdi_child", lambda n: None)(list_name)
            or getattr(client, "_find_non_main_child", lambda n: None)(list_name))


def _wait_open_child(client, list_name, timeout=12.0):
    """等目标列表 MDI 子窗打开且 SDate/EDate 控件可读；返回子窗控件（超时返回最后一个或 None）。"""
    end = time.time() + timeout
    child = None
    while time.time() < end:
        child = (getattr(client, "_find_mdi_child", lambda n: None)(list_name)
                 or getattr(client, "_find_non_main_child", lambda n: None)(list_name))
        if child is not None:
            try:
                s = child.Control(searchDepth=12, AutomationId="SDate")
                e = child.Control(searchDepth=12, AutomationId="EDate")
                if s.Exists(0.2) and e.Exists(0.2):
                    return child
            except Exception:
                pass
        time.sleep(0.3)
    return child


def _click_query_safely(client, list_name, log=None):
    """只点列表查询区【查询】按钮刷新数据；绝不点击/输入快速搜索栏。"""
    try:
        clickq = getattr(client, "_click_list_query", None)
        if callable(clickq):
            ok = clickq(list_name, wait=1.5)
        else:
            child = (getattr(client, "_find_mdi_child", lambda n: None)(list_name)
                     or getattr(client, "_find_non_main_child", lambda n: None)(list_name))
            btn = child.Control(searchDepth=10, AutomationId="tQuery") if child is not None else None
            ok = bool(btn is not None and btn.Exists(0.3))
            if ok:
                r = btn.BoundingRectangle
                pyautogui.click(r.xcenter(), r.ycenter())
                time.sleep(1.5)
        if ok and log:
            log(f"[日期同步] 『{list_name}』已点一次【查询】")
        return bool(ok)
    except Exception as e:
        if log:
            log(f"[日期同步] 『{list_name}』点【查询】异常（继续回读校验）：{type(e).__name__}: {e}")
        return False


def _retry_open_list(client, list_name, log=None, attempts=3, wait_each=15.0):
    """列表窗口没打开时的明确重试打开：激活 POC → 点击顶部入口 → 等列表窗/SDate/EDate 就绪。
    绝不把“没打开”当成日期不一致，也不回退主窗读日期。返回子窗控件；仍失败返回 None。"""
    log = log or (lambda m: None)
    nav = getattr(client, "navigate_to", None)
    if not callable(nav):
        return None
    for i in range(1, max(1, int(attempts)) + 1):
        if i > 1:
            log(f"[列表打开] 第 {i}/{attempts} 次重试打开『{list_name}』（重新激活 POC 并点击入口）…")
        try:
            _activate_main(client)
            time.sleep(0.35)
            nav(list_name)
        except Exception as e:
            log(f"[列表打开] 第 {i}/{attempts} 次点击入口失败：{type(e).__name__}: {e}")
            time.sleep(1.2)
            continue
        child = _wait_open_child(client, list_name, timeout=float(wait_each))
        if child is not None:
            if i > 1:
                log(f"[列表打开] 第 {i}/{attempts} 次重试后『{list_name}』已打开")
            return child
        log(f"[列表打开] 第 {i}/{attempts} 次点击入口后 {int(wait_each)}s 内未等到『{list_name}』列表窗")
        time.sleep(1.0)
    return None


def _close_and_reopen_list(client, list_name, log=None):
    """关掉已打开的入库/出库列表窗口，重新点击顶部入口打开新页。
    只关列表类子窗，不碰未保存单据窗；重开时明确重试，不会把“未打开”误判成日期问题。"""
    log = log or (lambda m: None)
    closed = []
    try:
        close_all = getattr(client, "_close_list_windows", None)
        if callable(close_all):
            closed = close_all(keep=list_name, include_keep=True, log=log) or []
        else:
            close_one = getattr(client, "_close_mdi_child", None)
            if callable(close_one) and close_one(list_name):
                closed = [list_name]
    except Exception as e:
        log(f"[日期同步] 关闭旧列表窗口异常（继续重新打开）：{type(e).__name__}: {e}")
    log(f"[日期同步] 『{list_name}』旧窗口日期不对齐，关闭旧窗口重新点击入口"
        + (f"（已关闭：{'、'.join(closed)}）" if closed else "（无旧窗口）"))
    child = _retry_open_list(client, list_name, log=log, attempts=3, wait_each=15.0)
    if child is None:
        log(f"[列表打开] 『{list_name}』关闭旧窗后重试打开 3 次仍无列表窗")
        return None
    _activate_main(client)
    time.sleep(0.6)
    # 新打开的页签不会自动加载数据，点一次【查询】按默认最新日期刷新（只点查询按钮，不碰搜索栏）
    _click_query_safely(client, list_name, log=log)
    time.sleep(1.2)  # 让新页默认查询刷新完
    _activate_main(client)
    return child


def _poll_ctrl_aligned(child, target, timeout=3.0):
    """轮询回读列表查询区 SDate/EDate，直到两者都解析为目标日期或超时（控件 Name 偶尔滞后）。
    返回 (final_dict, ctrl_ok)。"""
    end = time.time() + timeout
    final = {}
    while True:
        final = {}
        for key, aid in DATE_IDS.items():
            try:
                ctrl = child.Control(searchDepth=12, AutomationId=aid)
                if ctrl.Exists(0.2):
                    try:
                        ctrl.Refresh()
                    except Exception:
                        pass
                    final[key] = read_pane_value(ctrl)
                else:
                    final[key] = ""
            except Exception:
                final[key] = ""
        if parse_date(final.get("start")) == target and parse_date(final.get("end")) == target:
            return final, True
        if time.time() >= end:
            return final, False
        time.sleep(0.4)


def sync_read_dates(client, list_names, date_str, log=None, navigate=True):
    """读取 POC 数据前，把列表查询日期同步到助手选定的业务日期。

    口径（用户要求）：
      1. 先读 POC 列表查询区 SDate/EDate 当前日期，与业务日期比较；
      2. 已一致 → 不重复切换，直接允许读取；
      3. 不一致 → 关闭已有入库/出库列表窗口，重新点击顶部入口打开新页（默认最新日期），
         再回读控件 + 单号日期校验；只关开一次，不反复重开；
         列表窗口没打开（或打不开）时明确按“POC 列表页未打开”重试打开并报错，绝不回退主窗、
         不把“未打开”误判成“日期不一致”；
      4. 仍不一致 → 返回 (False, "POC 日期切换失败，当前仍为 X 月 X 日，已停止读取")，
         调用方必须停止读取，禁止拿旧日期的数据去比对/录入新日期的报表。

    每个列表固定记一行日志：读取前 POC 原日期 → 切换后日期 → 校验结果。
    返回 (ok: bool, msg: str)。
    """
    log = log or (lambda m: None)
    target = parse_date(date_str) or str(date_str or "").strip()
    if not target:
        return True, ""
    import datetime as _dt
    today = _dt.date.today().isoformat()
    for list_name in list_names or []:
        opened_fresh = False
        if navigate:
            opened_fresh = _find_list_child(client, list_name) is None
            # 目标列表已在工作区打开→直接激活复用，不关闭不重开；只有确实没打开才导航打开一次。
            try:
                ensure = getattr(client, "ensure_list_open_reuse", None)
                if callable(ensure):
                    ensure(list_name, log=log)
                else:
                    client.navigate_to(list_name)
            except Exception as e:
                log(f"[列表打开] 『{list_name}』首次点击入口异常：{type(e).__name__}: {e}")
            if opened_fresh:
                # 新开页签不会自动加载列表，先等控件出来并点一次【查询】，让它按默认最新日期加载
                child = _wait_open_child(client, list_name, timeout=12.0)
                if child is None:
                    # 没打开：明确重试打开，绝不把它当成“日期不一致”，也不回退主窗读日期
                    log(f"[列表打开] 『{list_name}』首次打开未等到列表窗，按“列表未打开”重试打开（不判日期）…")
                    child = _retry_open_list(client, list_name, log=log, attempts=3, wait_each=15.0)
                if child is not None:
                    _activate_main(client)
                    time.sleep(0.5)
                    _click_query_safely(client, list_name, log=log)
                    time.sleep(1.2)
            else:
                time.sleep(0.6)
        child = _find_list_child(client, list_name)
        if child is None:
            if navigate:
                msg = (f"POC 列表页未打开：『{list_name}』重试打开仍无列表窗口，已停止读取"
                       "（请确认 POC 窗口未被其它软件遮挡/无弹窗挡住后点『重连 POC』）")
            else:
                msg = f"POC 列表页未打开：『{list_name}』当前不在工作区，已停止读取"
            log(f"[列表打开] 『{list_name}』{msg}")
            return False, msg
        _activate_main(client)
        time.sleep(0.5)
        before = read_list_date_controls(client, list_name) or {}
        before_disp = fmt_range(before.get("start"), before.get("end"))
        rows, dates = _list_rows_and_dates(client, list_name)
        if (before.get("iso_start") == target and before.get("iso_end") == target
                and ((not dates) or dates == {target})):
            log(f"[日期同步] 『{list_name}』读取前 POC 原日期 {before_disp} → 无需切换（已一致） "
                f"→ 校验结果：一致（目标 {target}，列表 {len(rows)} 张单）")
            continue

        # 日期不对齐：按用户要求直接关闭旧窗口、重新点击入口；新打开的列表默认就是最新日期。
        child = _close_and_reopen_list(client, list_name, log=log)
        if child is None:
            msg = (f"POC 列表页未打开：关闭旧窗口后重试打开『{list_name}』仍无列表窗，已停止读取"
                   "（请确认 POC 窗口未被其它软件遮挡/无弹窗挡住后点『重连 POC』）")
            log(f"[列表打开] 『{list_name}』{msg}")
            return False, msg
        final = read_list_date_controls(client, list_name) or {}
        after_disp = fmt_range(final.get("start"), final.get("end"))
        rows, dates = _list_rows_and_dates(client, list_name)
        ctrl_ok = final.get("iso_start") == target and final.get("iso_end") == target
        ok = ctrl_ok and ((not dates) or dates == {target})
        log(f"[日期同步] 『{list_name}』关闭旧窗口重新打开后：控件 {final.get('start', '')} ~ "
            f"{final.get('end', '')}，列表单号日期 {sorted(dates) or '（空）'}，{len(rows)} 张单 → "
            + ("校验通过" if ok else "仍不是目标日期"))
        if ok:
            log(f"[日期同步] 『{list_name}』读取前 POC 原日期 {before_disp} → 重开后 {after_disp} "
                f"→ 校验结果：一致（目标 {target}，列表 {len(rows)} 张单）")
            continue

        # 只有查历史日期（目标≠今天）时，新页默认今天，才需要定点写一次日期；
        # 今天的数据重开新页仍不对齐则直接停下，绝不反复关开或往日期区乱写。
        if target != today:
            for _key, aid in DATE_IDS.items():
                ctrl = child.Control(searchDepth=12, AutomationId=aid)
                if not ctrl.Exists(0.5):
                    msg = (f"POC 日期切换失败，『{list_name}』找不到日期控件 {aid}，"
                           f"当前仍为 {after_disp}，已停止读取")
                    log(f"[日期同步] 『{list_name}』{msg}")
                    return False, msg
                write_date_pane(client, ctrl, target)
            btn = child.Control(searchDepth=10, AutomationId="tQuery")
            if btn.Exists(0.5):
                r = btn.BoundingRectangle
                pyautogui.click(r.xcenter(), r.ycenter())
            time.sleep(2.0)
            final, ctrl_ok = _poll_ctrl_aligned(child, target)
            after_disp = fmt_range(final.get("start"), final.get("end"))
            rows, dates = _list_rows_and_dates(client, list_name)
            ok = ctrl_ok and ((not dates) or dates == {target})
            log(f"[日期同步] 『{list_name}』写历史日期 {target} 后：控件 {final.get('start', '')} ~ "
                f"{final.get('end', '')}，{len(rows)} 张单 → "
                + ("校验通过" if ok else "仍不是目标日期"))
            if ok:
                log(f"[日期同步] 『{list_name}』读取前 POC 原日期 {before_disp} → 切换后 {after_disp} "
                    f"→ 校验结果：一致（目标 {target}，列表 {len(rows)} 张单）")
                continue
        cur_disp = after_disp
        if dates and dates != {target}:
            cur_disp = "、".join(fmt_cn(d) for d in sorted(dates))
        msg = f"POC 日期切换失败，当前仍为 {cur_disp}，已停止读取"
        log(f"[日期同步] 『{list_name}』读取前 POC 原日期 {before_disp} → 切换后 {cur_disp} → 校验结果：失败；{msg}")
        return False, msg
    return True, ""


class Preflight:
    """录入前复位：关残留单据窗 → 列表日期对齐 → 记日志。"""

    def __init__(self, client, cfg, log, date_str, ask=None, export_dir=None):
        self.c = client
        self.cfg = cfg
        self.log = log or (lambda m: None)
        self.date = (date_str or "").strip()
        self.ask = ask                     # ask(title, text) -> bool；None 表示无人值守
        self.export_dir = export_dir or HERE
        self.closed = []
        self.residues = []
        self.list_dates = {}
        self.date_error = ""               # 日期切换失败时的明确提示（含「当前仍为 X 月 X 日，已停止读取」）

    # ---------- 1. 关掉残留单据编辑窗 ----------
    def _doc_children(self):
        out = []
        for title in DOC_TITLES:
            h = self.c._find_child_hwnd(title)
            if h and h not in [x[1] for x in out]:
                out.append((title, h))
        return out

    @staticmethod
    def _snapshot(doc):
        """读单据窗头部 + 明细，判断是否有未保存的半填内容。"""
        head = {}

        def field(aid):
            try:
                c = doc.Control(searchDepth=14, AutomationId=aid)
                return read_pane_value(c) if c.Exists(0.2) else ""
            except Exception:
                return ""

        head["单号"] = field("tCode")
        head["日期"] = field("tDate")
        head["仓库"] = field("tWare")
        head["操作人"] = field("tUser")
        head["供应商"] = field("tVendor") or field("tSup")
        head["调拨出库仓库"] = field("tOutWare")
        rows = []
        pat = re.compile(r"^(.+?)\s*row\s*(\d+)\s*$")
        cells = {}

        def walk(x, d=0):
            if d > 14:
                return
            try:
                if x.ControlTypeName == "DataItemControl":
                    m = pat.match((x.Name or "").strip())
                    if m:
                        col, rn = m.group(1).strip(), int(m.group(2))
                        try:
                            v = x.GetValuePattern().Value
                        except Exception:
                            v = None
                        if v not in (None, ""):
                            cells.setdefault(rn, {})[col] = v
                for ch in x.GetChildren():
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(doc)
        for rn in sorted(cells):
            row = cells[rn]
            if row.get("批号") or row.get("批次") or row.get("存货名称"):
                rows.append({k: row.get(k, "") for k in ("批号", "存货名称", "件数", "重量", "货位")})
                if row.get("批次"):
                    rows[-1]["批号"] = row.get("批次")
        return head, rows

    def close_open_docs(self):
        for title, h in self._doc_children():
            self.c._force_front(h, maximize=False)
            time.sleep(0.3)
            doc = ua.ControlFromHandle(h)
            head, rows = self._snapshot(doc)
            filled = [r for r in rows if str(r.get("件数") or "").strip() not in ("", "0", "0.00")]
            has_residue = bool(filled) or bool(head.get("供应商") or head.get("调拨出库仓库"))
            if has_residue:
                desc = ("头部 " + "、".join(f"{k}={v}" for k, v in head.items() if v)
                        + "；明细 " + " ".join(
                            f"[{r.get('存货名称') or r.get('批号')}] {r.get('件数')}件/{r.get('重量')}"
                            for r in filled))
                self.residues.append({"title": title, "head": head, "rows": filled, "desc": desc})
                self.log(f"  [残留] 『{title}』有未保存内容：{desc}")
                if self.ask is not None:
                    ok = self.ask(
                        "发现未保存的残留单据",
                        f"『{title}』里有没保存的内容：\n{desc}\n\n"
                        f"已把内容写进日志。是否关闭该窗口（不保存）继续？")
                    if not ok:
                        self.log(f"  [残留] 用户选择保留『{title}』，本次录入中止")
                        return False
            try:
                doc.GetWindowPattern().Close()
            except Exception as e:
                self.log(f"  [关窗失败] 『{title}』{e}")
                continue
            time.sleep(1.0)
            for lb in ("否(&N)", "否", "不保存"):
                b = self.c.main.ButtonControl(searchDepth=12, Name=lb)
                if b.Exists(0.6):
                    r = b.BoundingRectangle
                    pyautogui.click(r.xcenter(), r.ycenter())
                    time.sleep(0.8)
                    break
            self.closed.append(title)
            self.log(f"  [关窗] 已关闭『{title}』（不保存）")
        if self.residues:
            self._export_residues()
        return True

    def _export_residues(self):
        path = os.path.join(self.export_dir,
                            f"未保存残留清单_{time.strftime('%Y%m%d_%H%M%S')}.csv")
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["窗口", "单号", "日期", "仓库", "操作人", "供应商", "调拨出库仓库",
                            "批号", "存货名称", "件数", "重量", "货位"])
                for it in self.residues:
                    head = it["head"]
                    if not it["rows"]:
                        w.writerow([it["title"], head.get("单号", ""), head.get("日期", ""),
                                    head.get("仓库", ""), head.get("操作人", ""),
                                    head.get("供应商", ""), head.get("调拨出库仓库", ""),
                                    "", "", "", "", ""])
                    for r in it["rows"]:
                        w.writerow([it["title"], head.get("单号", ""), head.get("日期", ""),
                                    head.get("仓库", ""), head.get("操作人", ""),
                                    head.get("供应商", ""), head.get("调拨出库仓库", ""),
                                    r.get("批号", ""), r.get("存货名称", ""),
                                    r.get("件数", ""), r.get("重量", ""), r.get("货位", "")])
            self.log(f"  [残留清单] 已导出 {path}")
        except Exception as e:
            self.log(f"  [残留清单] 导出失败：{e}")

    # ---------- 2. 列表查询日期对齐 ----------
    def set_list_date(self, list_name):
        """把列表查询日期对齐到业务日期：一致不切换；不一致关旧窗口重新点入口。
        失败时把明确提示写入 self.date_error，调用方必须停止本次录入/读取。"""
        if not self.date:
            self.log("  [日期] 没有目标日期，跳过列表日期设置")
            return False
        ok, msg = sync_read_dates(self.c, [list_name], self.date, self.log, navigate=True)
        try:
            cur = read_list_date_controls(self.c, list_name) or {}
            self.list_dates[list_name] = {"start": cur.get("start", ""),
                                          "end": cur.get("end", ""), "ok": bool(ok)}
        except Exception:
            pass
        if not ok:
            self.date_error = msg or "POC 日期切换失败，已停止读取"
            return False
        return True

    # ---------- 3. 入口 ----------
    def run(self, list_names, skip_date=False):
        self.log(f"=== 录入前复位：目标业务日期 {self.date or '（未指定）'} ===")
        if not self.close_open_docs():
            return False
        if not self.closed:
            self.log("  [关窗] 没有残留单据窗")
        if skip_date:
            # 比对前还要按日期同步重新打开列表并读取，这里不重复同步（少关开一次窗口）
            self.log("=== 复位完成：残留单据窗已处理；列表查询日期由随后的读取前同步统一对齐 ===")
            return True
        date_ok = True
        for name in list_names:
            if not self.set_list_date(name):
                date_ok = False
        self.date_filter_needed = not date_ok
        if date_ok:
            self.log("=== 复位完成："
                     + (f"已关窗口 {self.closed}，" if self.closed else "无残留窗口，")
                     + f"列表查询日期已对齐 {self.date} ===")
            return True
        self.log("=== 复位失败："
                 + (self.date_error or "列表查询日期没能对齐目标业务日期")
                 + "（禁止拿旧日期数据比对/录入）===")
        return False


def assert_doc_date(client, doc_hwnd, date_str, log=None, tag=""):
    """只读断言单据日期（保存后 / 审核前用，不再改写）。不一致抛错，禁止保存/审核。"""
    log = log or (lambda m: None)
    if not date_str:
        return ""
    doc = ua.ControlFromHandle(doc_hwnd)
    ctrl = doc.Control(searchDepth=14, AutomationId="tDate")
    got = read_pane_value(ctrl) if ctrl.Exists(0.3) else ""
    ok = parse_date(got) == date_str
    log(f"    [单据日期校验{('·' + tag) if tag else ''}] 当前 {got!r}，应为 {date_str} → "
        + ("一致" if ok else "不一致，禁止保存/审核"))
    if not ok:
        raise RuntimeError(f"单据日期不是本次业务日期：当前 {got!r}，应为 {date_str}")
    return got


def ensure_doc_date(client, doc_hwnd, date_str, log=None, retries=2):
    """单据『日期』写成目标日期并回读断言；不一致重试，仍失败抛错（调用方据此中止）。"""
    log = log or (lambda m: None)
    if not date_str:
        return ""
    doc = ua.ControlFromHandle(doc_hwnd)
    ctrl = doc.Control(searchDepth=14, AutomationId="tDate")
    if not ctrl.Exists(0.5):
        raise RuntimeError("单据窗里找不到『日期』控件 tDate")
    # 先读当前值：已是目标日期就不重写（保存前二次校验、当天新单默认日期等场景省去无谓写入等待）
    try:
        cur = read_pane_value(ctrl)
        if parse_date(cur) == date_str:
            log(f"    [单据日期] 当前 {cur!r} 已等于目标 {date_str}，无需重写")
            return cur
    except Exception:
        pass
    got = ""
    for i in range(retries + 1):
        got = write_date_pane(client, ctrl, date_str)
        ok = parse_date(got) == date_str
        log(f"    [单据日期] 写 {date_str} → 回读 {got!r} → {'一致' if ok else '不一致'}"
            + ("" if ok else f"（第 {i + 1} 次重试）"))
        if ok:
            return got
    raise RuntimeError(f"单据日期设置失败：期望 {date_str}，回读 {got!r}，已中止本单")