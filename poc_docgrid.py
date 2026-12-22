# -*- coding: utf-8 -*-
"""POC 单据明细网格（DevExpress 风格）通用读写辅助。

设计要点（2026-12-20 重写）：
- 只通过 UIA 控件树定位单元格/滚动条/滚动按钮，禁止固定屏幕坐标与固定行号填数。
- POC 明细网格是虚拟滚动 + 自绘底栏：UIA 的 ValuePattern.SetValue 实测只读（SetValue 不改值），
  写入必须点中 UIA 定位到的单元格后用键盘粘贴+回车。
- 可见行由 UIA DataItemControl 的 Name（形如『件数 row 0』）读取；绝对记录号靠底部状态栏
  『记录 X of N』（屏幕截图 OCR 局部条带）。翻页用网格滚动条的『上一页/下一页/上一行/向下一行』
  按钮（UIA 取矩形后点击），全程不依赖鼠标当前位置。
"""
import re
import threading
import time

_OCR_ENGINE = None
_OCR_LOCK = threading.Lock()


def _ocr():
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        from rapidocr_onnxruntime import RapidOCR
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


def ocr_image(im):
    """对 PIL.Image 做 OCR，返回 [(text, box, score)]。"""
    with _OCR_LOCK:
        res, _ = _ocr()(im)
    out = []
    for item in (res or []):
        try:
            out.append((str(item[1]), item[0], float(item[2])))
        except Exception:
            continue
    return out


def _num(v):
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return None


class DocGrid:
    """绑定到一个 POC 单据窗口（UIA WindowControl）的明细网格。"""

    _CELL_RE = re.compile(r"^(.*?)\s+row\s+(\d+)\s*$")

    def __init__(self, win, log=print, get_clipboard=None, set_clipboard=None):
        self.win = win
        self.log = log or (lambda *_a, **_k: None)
        self._get_clipboard = get_clipboard
        self._set_clipboard = set_clipboard
        self._grid = None
        self._data = None

    # ---------- 基础定位 ----------
    def _walk(self, ctrl, depth=0, max_depth=14):
        if depth > max_depth:
            return
        try:
            yield ctrl
            for ch in ctrl.GetChildren():
                yield from self._walk(ch, depth + 1, max_depth)
        except Exception:
            return

    def _find_grid(self):
        if self._grid is not None:
            return self._grid
        try:
            g = self.win.TableControl(searchDepth=10, AutomationId="gridControlOut")
            if g is not None and g.Exists(0.2):
                self._grid = g
                return g
        except Exception:
            pass
        # 兜底：找包含『批号』表头/『件数 row』单元格的 TableControl
        for c in self._walk(self.win, 0, 12):
            try:
                if c.ControlTypeName != "TableControl":
                    continue
                has = False
                for d in self._walk(c, 0, 8):
                    try:
                        nm = d.Name or ""
                        if (d.ControlTypeName == "HeaderControl" and nm.strip() == "批号") or \
                                (d.ControlTypeName == "DataItemControl" and nm.startswith("件数 row ")):
                            has = True
                            break
                    except Exception:
                        pass
                if has:
                    self._grid = c
                    return c
            except Exception:
                pass
        return None

    def _find_data_panel(self):
        grid = self._find_grid()
        if grid is None:
            return None
        if self._data is not None:
            return self._data
        cands = []
        for c in self._walk(grid, 0, 12):
            try:
                if c.ControlTypeName == "CustomControl" and (c.Name or "").strip() == "数据面板":
                    cands.append(c)
            except Exception:
                pass
        for c in cands:
            try:
                for ch in c.GetChildren():
                    nm = ch.Name or ""
                    if nm.startswith("行 ") or (" row " in nm and ch.ControlTypeName == "DataItemControl"):
                        self._data = c
                        return c
            except Exception:
                pass
        self._data = cands[0] if cands else None
        return self._data

    def _cell_val(self, ctrl) -> str:
        v = None
        try:
            v = ctrl.GetValuePattern().Value
        except Exception:
            v = None
        if v is None:
            try:
                v = ctrl.GetLegacyIAccessiblePattern().Value
            except Exception:
                v = None
        return "" if v is None else str(v).strip()

    def visible_rows(self):
        """返回当前可见行列表：[{列名: {"value": str, "ctrl": ctrl, "rect": (l,t,r,b)}}]，按可视顺序。"""
        panel = self._find_data_panel()
        if panel is None:
            return []
        groups = {}

        def rec(c, d=0):
            if d > 10:
                return
            try:
                nm = c.Name or ""
                if c.ControlTypeName == "DataItemControl":
                    m = self._CELL_RE.match(nm.strip())
                    if m:
                        col, idx = m.group(1).strip(), int(m.group(2))
                        rr = c.BoundingRectangle
                        if rr.right > rr.left and rr.bottom > rr.top:
                            groups.setdefault(idx, {})[col] = {
                                "value": self._cell_val(c),
                                "ctrl": c,
                                "rect": (rr.left, rr.top, rr.right, rr.bottom),
                            }
                for ch in c.GetChildren():
                    rec(ch, d + 1)
            except Exception:
                pass
        rec(panel, 0)
        return [groups[i] for i in sorted(groups)]

    def row_values(self, row: dict) -> dict:
        return {col: cell.get("value", "") for col, cell in (row or {}).items()}

    def signature(self, rows=None):
        rows = self.visible_rows() if rows is None else rows
        return [";".join(f"{k}={self.row_values(r).get(k, '')}" for k in sorted(r)) for r in rows]

    # ---------- 滚动条（程序控制） ----------
    def _scroll_btn(self, name: str):
        grid = self._find_grid()
        if grid is None:
            return None
        sbs = []
        for c in self._walk(grid, 0, 10):
            try:
                if c.ControlTypeName == "ScrollBarControl":
                    sbs.append(c)
            except Exception:
                pass
        for sb in sbs:
            try:
                kids = sb.GetChildren()
            except Exception:
                continue
            names = {(k.Name or "").strip() for k in kids if k.ControlTypeName == "ButtonControl"}
            if not ({"上一行", "下一行", "上一页", "下一页", "向下一行", "向上一行"} & names):
                continue
            for k in kids:
                if k.ControlTypeName == "ButtonControl" and (k.Name or "").strip() == name:
                    try:
                        r = k.BoundingRectangle
                        if r.right > r.left and r.bottom > r.top:
                            return k
                    except Exception:
                        pass
        return None

    def _click_scroll(self, name: str, wait: float = 0.4) -> bool:
        b = self._scroll_btn(name)
        if b is None:
            return False
        try:
            import pyautogui
            r = b.BoundingRectangle
            pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
            time.sleep(wait)
            return True
        except Exception:
            return False

    def activate(self):
        """把单据窗恢复到前台/非最小化，否则滚动条按钮点击可能落空（翻页无效）。"""
        try:
            import win32gui, win32con
            hwnd = self.win.NativeWindowHandle
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                time.sleep(0.25)
            try:
                win32gui.SetForegroundWindow(hwnd)
            except Exception:
                try:
                    win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
                    win32gui.BringWindowToTop(hwnd)
                except Exception:
                    pass
            time.sleep(0.12)
        except Exception:
            try:
                self.win.SetFocus()
            except Exception:
                pass

    def scroll_to_top(self, max_steps: int = 40):
        self.activate()
        for _ in range(max_steps):
            before = self.signature()
            ok = self._click_scroll("上一页")
            if not ok:
                ok = self._click_scroll("上一行")
            if not ok:
                break
            after = self.signature()
            if before == after:
                # 首次可能因窗口刚激活而落空，补点一次再判定
                if ok and self._click_scroll("上一页", wait=0.5):
                    after2 = self.signature()
                    if after2 != before:
                        continue
                break

    def scroll_to_bottom(self, max_steps: int = 80):
        self.activate()
        for _ in range(max_steps):
            before = self.signature()
            ok = self._click_scroll("下一页")
            if not ok:
                ok = self._click_scroll("向下一行")
            if not ok:
                break
            after = self.signature()
            if before == after:
                if ok and self._click_scroll("下一页", wait=0.5):
                    if self.signature() != before:
                        continue
                break

    def scroll_one_page_down(self) -> bool:
        before = self.signature()
        for wait in (0.45, 0.6):
            if self._click_scroll("下一页", wait=wait) and self.signature() != before:
                return True
            if self._click_scroll("向下一行", wait=wait) and self.signature() != before:
                return True
            self.activate()
        return False

    # ---------- 底部『记录 X of N』与合计 ----------
    def _win_rect(self):
        try:
            import win32gui
            return win32gui.GetWindowRect(self.win.NativeWindowHandle)
        except Exception:
            r = self.win.BoundingRectangle
            return (r.left, r.top, r.right, r.bottom)

    def read_status(self, retries: int = 2):
        """OCR 读底部左侧『记录 X of N』，返回 (cur, total, raw_text)。"""
        from PIL import ImageGrab
        last_raw = ""
        for _ in range(max(1, retries)):
            try:
                x0, y0, x1, y1 = self._win_rect()
                w = x1 - x0
                im = ImageGrab.grab(bbox=(x0 + 2, y1 - 32, x0 + min(330, w), y1 - 1))
                for txt, _box, _score in ocr_image(im):
                    raw = txt.strip()
                    last_raw += raw + " | "
                    s = re.sub(r"\s+", "", raw)
                    m = re.search(r"记录?[^0-9]{0,3}(\d+)[^0-9A-Za-z]{0,4}(?:of|0f|OF|oF)[^0-9]{0,3}(\d+)", s, re.I)
                    if not m:
                        m = re.search(r"记录?[^0-9]{0,3}(\d+)\D+(\d+)", s)
                    if m:
                        return int(m.group(1)), int(m.group(2)), raw
            except Exception as e:
                last_raw += f"<{type(e).__name__}:{e}>"
            time.sleep(0.15)
        return None, None, last_raw

    def read_totals(self, retries: int = 2):
        """OCR 读底部合计栏（件数、重量），返回 ((pieces, weight), raw_list)。"""
        from PIL import ImageGrab
        raw_all = []
        for _ in range(max(1, retries)):
            try:
                x0, y0, x1, y1 = self._win_rect()
                im = ImageGrab.grab(bbox=(x0, y1 - 54, x1, y1 - 1))
                items = ocr_image(im)
                cands = []
                for txt, box, _score in items:
                    s = txt.strip().replace(",", "").replace("，", "")
                    raw_all.append(s)
                    if "记录" in s:
                        continue
                    m = re.fullmatch(r"-?\d+(?:\.\d+)?", s)
                    if not m:
                        continue
                    cy = (box[0][1] + box[2][1]) / 2.0
                    cx = (box[0][0] + box[2][0]) / 2.0
                    # 状态栏在窗口最底 20px 内，合计栏在状态栏上方
                    if cy > im.height - 22:
                        continue
                    cands.append((cx, s, "." in s))
                dec = [c for c in cands if c[2]]
                use = dec if len(dec) >= 2 else cands
                use.sort(key=lambda c: c[0])
                if len(use) >= 2:
                    return (float(use[0][1]), float(use[1][1])), raw_all
            except Exception as e:
                raw_all.append(f"<{type(e).__name__}:{e}>")
            time.sleep(0.15)
        return (None, None), raw_all

    # ---------- 行读取 ----------
    def click_row_cell(self, vis_idx: int, col: str = "件数", pause: float = 0.28) -> bool:
        rows = self.visible_rows()
        if vis_idx < 0 or vis_idx >= len(rows):
            return False
        target = None
        for cname, cell in rows[vis_idx].items():
            if cname == col or cname.startswith(col):
                target = cell
                break
        if target is None:
            # 该行无此列，退点该行任意单元格
            target = next(iter(rows[vis_idx].values()), None)
        if target is None:
            return False
        try:
            import pyautogui
            l, t, r, b = target["rect"]
            pyautogui.click((l + r) // 2, (t + b) // 2)
            time.sleep(pause)
            return True
        except Exception:
            return False

    def record_count(self):
        """滚动到顶，点首行后 OCR 读总记录数。返回 (cur,total,raw)；空表返回 (0,0,'empty')。"""
        self.scroll_to_top()
        rows = self.visible_rows()
        if not rows:
            return 0, 0, "empty"
        for _ in range(3):
            self.click_row_cell(0)
            cur, total, raw = self.read_status(retries=2)
            if cur is not None and total is not None:
                return cur, total, raw
            time.sleep(0.25)
        return None, None, "status-unreadable"

    def goto_bottom_focus_last(self, expect_total=None):
        """滚到底 → 点最后一可见行 → OCR 读状态确认当前记录号=总记录数=expect_total。"""
        self.scroll_to_bottom()
        rows = self.visible_rows()
        if not rows:
            return None, None, "no-visible-row"
        for _ in range(3):
            self.click_row_cell(len(rows) - 1)
            cur, total, raw = self.read_status(retries=2)
            if cur is not None and total is not None:
                if expect_total is not None and total != expect_total:
                    time.sleep(0.3); continue
                return cur, total, raw
            time.sleep(0.25)
        return None, None, raw

    def collect_all_rows(self, log=None):
        """整单翻页回读：滚顶→逐页用滚动条翻页→以『记录 X of N』定位每页起始绝对记录号。
        返回 (rows_by_no: {1..N: {列:值}}, total, problems)。"""
        log = log or self.log
        self.activate()
        cur, total, raw = self.record_count()
        if cur is None:
            return {}, None, [f"无法读取明细底部『记录 X of N』（OCR 结果：{raw}）"]
        if total == 0:
            return {}, 0, []
        if cur != 1:
            # 没真正滚回顶部就再次强制滚顶重读，绝不在页面中间拼行号
            self.scroll_to_top()
            cur, total, raw = self.record_count()
            if cur != 1:
                return {}, total, [f"未能滚动到明细顶部：首行记录号为 {cur}（共 {total} 行），已停止整单回读"]
        vis = self.visible_rows()
        if not vis:
            return {}, total, ["表格顶部未读到可见行"]
        rows = {}
        problems = []
        def assign(start, vis_rows):
            for i, r in enumerate(vis_rows):
                no = start + i
                vals = self.row_values(r)
                if no in rows and rows[no] != vals:
                    problems.append(f"第 {no} 行两次回读不一致")
                rows[no] = vals
        start = cur
        assign(start, vis)
        # 校验本页末行的绝对记录号（只做诊断；若最终全部行都读齐则不作为错误）
        end_warn = None
        for _ in range(2):
            self.click_row_cell(len(vis) - 1)
            c2, t2, _ = self.read_status(retries=2)
            if c2 is None or c2 == start + len(vis) - 1:
                break
            time.sleep(0.25)
        if c2 is not None and c2 != start + len(vis) - 1:
            end_warn = f"翻页定位异常：页首记录 {start}，页末 OCR 为 {c2}（应有 {start + len(vis) - 1}）"
        prev_max = start + len(vis) - 1
        guard = 0
        while len(rows) < total and guard < 80:
            guard += 1
            if not self.scroll_one_page_down():
                break
            vis = self.visible_rows()
            if not vis:
                break
            self.click_row_cell(0)
            cur, tot, raw = self.read_status(retries=3)
            if cur is None:
                problems.append("翻页后无法读取记录计数")
                break
            if tot != total:
                problems.append(f"翻页后总记录数变化：{total} → {tot}")
                total = tot
            if cur > prev_max + 1:
                for missing in range(prev_max + 1, cur):
                    problems.append(f"翻页漏读第 {missing} 行")
            assign(cur, vis)
            prev_max = max(prev_max, cur + len(vis) - 1)
        if total is not None and len(rows) < total:
            if end_warn:
                problems.append(end_warn)
            miss = [i for i in range(1, total + 1) if i not in rows]
            problems.append(f"明细回读不完整：总记录数 {total}，只读到 {len(rows)} 行（缺 {miss[:10]}）")
        ordered = {i: rows[i] for i in sorted(rows) if 1 <= i <= (total or 0)}
        return ordered, total, problems

    # ---------- 单元格写入 ----------
    def write_cell(self, vis_idx: int, col: str, text: str) -> bool:
        """按控件行索引写入：先直接调用 UIA 控件值接口，再 SetFocus+键盘提交；
        仅当控件接口不可用时才退回 UIA 矩形中心点击。全程不写死屏幕坐标。"""
        rows = self.visible_rows()
        if vis_idx < 0 or vis_idx >= len(rows):
            return False
        target = None
        for cname, cell in rows[vis_idx].items():
            if cname == col or cname.startswith(col):
                target = cell
                break
        if target is None:
            return False
        ctrl = target.get("ctrl")
        if ctrl is not None:
            # 1) 直接控件值接口（若 POC 支持可写则最快，无需键盘）
            for pat in ("GetValuePattern", "GetLegacyIAccessiblePattern"):
                try:
                    p = getattr(ctrl, pat)()
                    p.SetValue(str(text))
                    time.sleep(0.12)
                    now = self._cell_val(ctrl)
                    if str(now).strip() == str(text).strip():
                        time.sleep(0.1)
                        return True
                except Exception:
                    pass
            # 2) 控件接口聚焦 + 键盘提交（不用屏幕坐标点击）
            try:
                ctrl.SetFocus()
                time.sleep(0.12)
                import pyautogui
                pyautogui.hotkey("ctrl", "a")
                time.sleep(0.06)
                if self._set_clipboard is not None:
                    self._set_clipboard(str(text))
                else:
                    import pyperclip
                    pyperclip.copy(str(text))
                pyautogui.hotkey("ctrl", "v")
                time.sleep(0.12)
                pyautogui.press("enter")
                time.sleep(0.25)
                now = self._cell_val(ctrl)
                if str(now).strip() == str(text).strip():
                    return True
            except Exception:
                pass
        # 3) 兜底：仍通过 UIA 控件接口聚焦+点击中心（不手写屏幕坐标）
        if ctrl is None:
            return False
        try:
            import pyautogui
            ctrl.Click()
            time.sleep(0.25)
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.06)
            if self._set_clipboard is not None:
                self._set_clipboard(str(text))
            else:
                import pyperclip
                pyperclip.copy(str(text))
            pyautogui.hotkey("ctrl", "v")
            time.sleep(0.12)
            pyautogui.press("enter")
            time.sleep(0.4)
            return True
        except Exception:
            return False