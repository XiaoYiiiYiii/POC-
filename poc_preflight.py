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
        try:
            return _dt.date(today.year, int(m.group(1)), int(m.group(2))).isoformat()
        except ValueError:
            return ""
    return ""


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
        c = self.c
        if not self.date:
            self.log("  [日期] 没有目标日期，跳过列表日期设置")
            return False
        c.navigate_to(list_name)
        time.sleep(1.0)
        child = c._find_mdi_child(list_name)
        if child is None:
            self.log(f"  [日期] 打不开列表『{list_name}』")
            return False
        c._force_front(child.NativeWindowHandle, maximize=False)
        time.sleep(0.5)
        final = {}
        for attempt in range(3):
            for key, aid in DATE_IDS.items():
                ctrl = child.Control(searchDepth=12, AutomationId=aid)
                if not ctrl.Exists(0.5):
                    self.log(f"  [日期] 列表『{list_name}』找不到日期控件 {aid}")
                    return False
                before = read_pane_value(ctrl)
                got = write_date_pane(c, ctrl, self.date)
                self.log(f"  [日期] 『{list_name}』{aid} {before!r} → {got!r}（第 {attempt + 1} 次）")
            btn = child.Control(searchDepth=10, AutomationId="tQuery")
            if btn.Exists(0.5):
                r = btn.BoundingRectangle
                pyautogui.click(r.xcenter(), r.ycenter())
            time.sleep(2.0)
            final = {}
            for key, aid in DATE_IDS.items():
                ctrl = child.Control(searchDepth=12, AutomationId=aid)
                final[key] = read_pane_value(ctrl) if ctrl.Exists(0.3) else ""
            # 以查询结果为准：列表里的单号日期必须全部等于目标日期（空列表也算对）
            try:
                rows = c._list_doc_rows(list_name)
            except Exception:
                rows = []
            dates = {doc_date_of(r.get("doc_no")) for r in (rows or [])} - {""}
            ok = (not dates) or dates == {self.date}
            self.log(f"  [日期] 『{list_name}』查询后 控件 {final['start']} ~ {final['end']}，"
                     f"列表单号日期 {sorted(dates) or '（空）'}，{len(rows or [])} 张单 → "
                     + ("已对齐目标日期" if ok else "仍不是目标日期"))
            if ok:
                self.list_dates[list_name] = {"start": final["start"], "end": final["end"],
                                              "ok": True, "docs": len(rows or [])}
                return True
        self.list_dates[list_name] = {"start": final.get("start", ""), "end": final.get("end", ""),
                                      "ok": False}
        self.log(f"  [日期] 『{list_name}』没能把查询日期改到 {self.date}，"
                 f"核对时改为按单号日期过滤（口径仍按目标日期）")
        return False

    # ---------- 3. 入口 ----------
    def run(self, list_names):
        self.log(f"=== 录入前复位：目标业务日期 {self.date or '（未指定）'} ===")
        if not self.close_open_docs():
            return False
        if not self.closed:
            self.log("  [关窗] 没有残留单据窗")
        date_ok = True
        for name in list_names:
            if not self.set_list_date(name):
                date_ok = False
        self.date_filter_needed = not date_ok
        self.log("=== 复位完成："
                 + (f"已关窗口 {self.closed}，" if self.closed else "无残留窗口，")
                 + (f"列表查询日期已对齐 {self.date} ===" if date_ok
                    else f"列表查询日期没能全部对齐（核对按单号日期 {self.date} 过滤兜底）==="))
        return True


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
    got = ""
    for i in range(retries + 1):
        got = write_date_pane(client, ctrl, date_str)
        ok = parse_date(got) == date_str
        log(f"    [单据日期] 写 {date_str} → 回读 {got!r} → {'一致' if ok else '不一致'}"
            + ("" if ok else f"（第 {i + 1} 次重试）"))
        if ok:
            return got
    raise RuntimeError(f"单据日期设置失败：期望 {date_str}，回读 {got!r}，已中止本单")