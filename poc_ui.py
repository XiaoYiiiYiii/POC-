"""POC 通用 UI 工具：按字段名（而非坐标/Tab 次数）定位与赋值，并回读校验。

设计原则：
1. 字段定位只认“标签名”，不认像素坐标、不认固定 Tab 次序；
2. 每次赋值后立刻回读该字段的显示值，若与期望不一致则重试，仍失败抛 FieldError；
3. 数字比较按容差，文本比较按归一化（去空白/全半角）后完全相等。
"""
import re
import time

import pyautogui
import uiautomation as ua


class FieldError(RuntimeError):
    pass


def norm(text):
    """去空白、去冒号、全半角归一后大写，用于标签/值比较。"""
    import unicodedata
    s = unicodedata.normalize("NFKC", str(text or ""))
    s = re.sub(r"[\s:：]", "", s)
    return s.upper()


def norm_name(text):
    """供应商/品牌等名称归一：去所有空白 + 全半角归一。"""
    import unicodedata
    s = unicodedata.normalize("NFKC", str(text or ""))
    return re.sub(r"\s+", "", s).upper()


def rect_center(rect):
    return (rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2


def as_box(rect):
    """把 uiautomation.Rect 或 [l,t,r,b] 统一成 (l, t, r, b)。"""
    if hasattr(rect, "left"):
        return rect.left, rect.top, rect.right, rect.bottom
    return rect[0], rect[1], rect[2], rect[3]


def find_descendant_window(root, name, timeout=3.0):
    """在 root 的 UI 树里找标题为 name 的子窗口（DevExpress 子窗不一定是顶层窗）。"""
    deadline = time.time() + timeout
    while time.time() < deadline:
        found = []

        def walk(c, d=0):
            if d > 12:
                return
            for ch in c.GetChildren():
                try:
                    if ch.ControlTypeName == "WindowControl" and (ch.Name or "").strip() == name and ch.NativeWindowHandle:
                        found.append(ch)
                except Exception:
                    pass
                walk(ch, d + 1)

        walk(root)
        if found:
            return found[0]
        time.sleep(0.25)
    return None


def _dataitems(root):
    out = []

    def walk(c, d=0):
        if d > 10:
            return
        for ch in c.GetChildren():
            try:
                if ch.ControlTypeName == "DataItemControl":
                    out.append(ch)
            except Exception:
                pass
            walk(ch, d + 1)

    walk(root)
    return out


def _editors_in(container, root=None, min_width=60):
    """收集几何上落在 container 范围内的编辑控件（编辑器与 DataItem 通常是兄弟节点，故从 root 全树找）。"""
    dr = container.BoundingRectangle
    search_root = root if root is not None else container
    eds = []

    def walk(c, d=0):
        if d > 10:
            return
        for ch in c.GetChildren():
            try:
                if ch.ControlTypeName in ("EditControl", "ComboBoxControl"):
                    r = ch.BoundingRectangle
                    if (dr.left <= r.left and r.right <= dr.right
                            and dr.top <= r.top and r.bottom <= dr.bottom
                            and (r.right - r.left) > min_width):
                        eds.append((ch, (r.right - r.left) * (r.bottom - r.top)))
            except Exception:
                pass
            walk(ch, d + 1)

    walk(search_root)
    eds.sort(key=lambda t: -t[1])
    return [e[0] for e in eds]


def field_control(root, label, timeout=0.5):
    """按标签名取字段的编辑控件。优先 DevExpress DataItem，其次标签 Text + 同行右侧编辑框。"""
    want = norm(label)
    deadline = time.time() + timeout
    while True:
        for di in _dataitems(root):
            if norm(di.Name) == want:
                eds = _editors_in(di, root=root)
                if eds:
                    return eds[0]
                return di
        # 回退：找同名 Text 标签，取同一行、右侧最近的编辑框
        texts, edits = [], []

        def walk(c, d=0):
            if d > 12:
                return
            for ch in c.GetChildren():
                try:
                    ct = ch.ControlTypeName
                    if ct == "TextControl" and norm(ch.Name) == want:
                        texts.append(ch)
                    elif ct in ("EditControl", "ComboBoxControl"):
                        edits.append(ch)
                except Exception:
                    pass
                walk(ch, d + 1)

        walk(root)
        if texts:
            t = texts[0].BoundingRectangle
            tc = (t.top + t.bottom) / 2
            cands = []
            for e in edits:
                r = e.BoundingRectangle
                if not (r.right - r.left) > 40:
                    continue
                ec = (r.top + r.bottom) / 2
                if abs(ec - tc) <= 10 and r.left >= t.right - 4 and r.left - t.right < 400:
                    cands.append((r.left, e))
            if cands:
                cands.sort(key=lambda x: x[0])
                return cands[0][1]
        if time.time() > deadline:
            return None
        time.sleep(0.1)


def read_value(ctrl):
    """读控件显示值：先 ValuePattern，再递归找子控件里的文本/取值。"""
    if ctrl is None:
        return ""
    try:
        v = ctrl.GetValuePattern().Value
        if v is not None and str(v).strip() != "":
            return str(v).strip()
    except Exception:
        pass

    def deep(c, d=0):
        if d > 6:
            return ""
        for ch in c.GetChildren():
            try:
                nm = (ch.Name or "").strip()
                if ch.ControlTypeName == "TextControl" and nm:
                    return nm
                tv = ch.GetValuePattern().Value
                if tv is not None and str(tv).strip() != "":
                    return str(tv).strip()
            except Exception:
                pass
            got = deep(ch, d + 1)
            if got:
                return got
        return ""

    got = deep(ctrl)
    if got:
        return got
    # DevExpress 的部分文本编辑框把显示值放在控件 Name 上
    try:
        nm = (ctrl.Name or "").strip()
        if nm and ctrl.ControlTypeName in ("EditControl", "ComboBoxControl"):
            return nm
    except Exception:
        pass
    return ""


def values_equal(actual, expected, numeric=False, tol=0.02):
    a, e = str(actual or "").strip(), str(expected or "").strip()
    if numeric:
        try:
            fa, fe = float(a.replace(",", "")), float(e.replace(",", ""))
            return abs(fa - fe) <= max(abs(fe) * tol, 0.011)
        except Exception:
            return False
    return norm(a) == norm(e)


def click_ctrl(ctrl):
    r = ctrl.BoundingRectangle
    pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)


def set_text_field(root, label, value, window_hwnd=None, attempts=3,
                   numeric=False, paste=None):
    """按字段名写值并回读校验。成功返回 True，失败抛 FieldError（含回读值）。"""
    last = None
    for _ in range(attempts):
        ctrl = field_control(root, label)
        if ctrl is None:
            last = "(找不到控件)"
            time.sleep(0.2)
            continue
        if window_hwnd:
            try:
                ua.ControlFromHandle(window_hwnd).SetFocus()
            except Exception:
                pass
        r = ctrl.BoundingRectangle
        pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
        time.sleep(0.2)
        pyautogui.hotkey("ctrl", "a")
        time.sleep(0.08)
        pyautogui.press("delete")
        time.sleep(0.05)
        if paste is None:
            pyautogui.typewrite(str(value), interval=0.03)
        else:
            paste(str(value))
            pyautogui.hotkey("ctrl", "v")
        time.sleep(0.15)
        pyautogui.press("tab")
        time.sleep(0.35)
        last = read_value(field_control(root, label))
        if values_equal(last, value, numeric=numeric):
            return True
    raise FieldError(f"字段「{label}」赋值失败：期望 {value!r}，回读 {last!r}")


def set_combo_field(root, label, value, window_hwnd=None, attempts=3):
    ctrl = field_control(root, label)
    if ctrl is None:
        raise FieldError(f"找不到下拉字段「{label}」")
    if values_equal(read_value(ctrl), value):
        return True
    r = ctrl.BoundingRectangle
    for i in range(1, 6):
        if window_hwnd:
            try:
                ua.ControlFromHandle(window_hwnd).SetFocus()
            except Exception:
                pass
        pyautogui.click((r.left + r.right) // 2, (r.top + r.bottom) // 2)
        time.sleep(0.2)
        pyautogui.hotkey("alt", "down")
        time.sleep(0.4)
        pyautogui.press("home")
        time.sleep(0.08)
        for _ in range(i - 1):
            pyautogui.press("down")
            time.sleep(0.08)
        pyautogui.press("enter")
        time.sleep(0.35)
        if values_equal(read_value(field_control(root, label)), value):
            return True
    got = read_value(field_control(root, label))
    raise FieldError(f"下拉「{label}」选择失败：期望 {value!r}，回读 {got!r}")


def _popup_windows(root):
    """收集 root 树里“无标题、尺寸较大”的浮层窗口（DevExpress 参照下拉都是这种）。"""
    out = []

    def walk(c, d=0):
        if d > 12:
            return
        for ch in c.GetChildren():
            try:
                if ch.ControlTypeName == "WindowControl" and ch.NativeWindowHandle:
                    r = ch.BoundingRectangle
                    if not (ch.Name or "").strip() and (r.bottom - r.top) > 120 and (r.right - r.left) > 120:
                        out.append((r.bottom - r.top, ch))
            except Exception:
                pass
            walk(ch, d + 1)

    walk(root)
    out.sort(key=lambda t: -t[0])
    return [x[1] for x in out]


def lookup_pick(root, label, expected, rows_reader, keyword=None,
                window_hwnd=None, attempts=3):
    """参照型字段（批次/等级等）：点『打开』→ 浮层列表 → 精确匹配行 → 双击选中，并回读校验。"""
    for _ in range(attempts):
        ctrl = field_control(root, label)
        if ctrl is None:
            raise FieldError(f"找不到参照字段「{label}」")
        if values_equal(read_value(ctrl), expected):
            return True
        # 点字段右侧的『打开』按钮
        btn = None
        try:
            for ch in ctrl.GetChildren():
                if ch.ControlTypeName == "ButtonControl" and (ch.Name or "").strip() == "打开":
                    btn = ch
                    break
        except Exception:
            pass
        if btn is None:
            r = ctrl.BoundingRectangle
            pyautogui.click(r.right - 8, (r.top + r.bottom) // 2)
        else:
            click_ctrl(btn)
        time.sleep(1.1)
        pops = _popup_windows(root)
        if not pops:
            time.sleep(0.8)
            pops = _popup_windows(root)
        if not pops:
            raise FieldError(f"参照「{label}」下拉未打开")
        pop = pops[0]
        if keyword:
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.1)
            pyautogui.typewrite(str(keyword), interval=0.03)
            time.sleep(0.25)
            pyautogui.press("enter")
            time.sleep(1.1)
            pops = _popup_windows(root)
            pop = pops[0] if pops else pop
        rows = rows_reader(pop)
        target, cell = None, None
        for row in rows:
            for col, info in row.items():
                if values_equal(info.get("value"), expected):
                    target, cell = row, info
                    break
            if target:
                break
        if not cell:
            pyautogui.press("esc")
            time.sleep(0.4)
            continue
        l, t, r, b = cell["rect"]
        pyautogui.doubleClick((l + r) // 2, (t + b) // 2)
        time.sleep(0.8)
        if values_equal(read_value(field_control(root, label)), expected):
            return True
    got = read_value(field_control(root, label))
    raise FieldError(f"参照「{label}」选择失败：期望 {expected!r}，回读 {got!r}")
