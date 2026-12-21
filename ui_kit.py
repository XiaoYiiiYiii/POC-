# -*- coding: utf-8 -*-
"""POC 出入库助手 — ttkbootstrap 浅色主题界面部件库（仅界面层，不含业务逻辑）。

从已确认的 ui_prototype.py 提炼通用部件，供 poc_assistant.py 接回功能时复用：
圆角卡片 Card、彩色标签 Pill、开关 Toggle、滚动容器 ScrollArea、分段方向组 SegmentGroup、
数字步进输入块 var_field_block、页面标题 / 指标卡 / 轻提示等。
"""
import tkinter as tk
from tkinter import ttk, font as tkfont

import ttkbootstrap as tb

# ---------------- 视觉规范 ----------------
BG = "#F3F5F9"
CARD = "#FFFFFF"
BORDER = "#E4E8F0"
BORDER_SOFT = "#EEF2F6"
TEXT = "#1F2937"
MUTED = "#6B7280"
SUBTLE = "#94A3B8"
PRIMARY = "#2563EB"
PRIMARY_DARK = "#1D4ED8"
PRIMARY_SOFT = "#EFF6FF"
SUCCESS = "#16A34A"
SUCCESS_SOFT = "#DCFCE7"
WARNING = "#F97316"
WARNING_SOFT = "#FFF7ED"
DANGER = "#DC2626"
DANGER_SOFT = "#FEE2E2"
HEADER_BG = "#1E293B"
ROW_ALT = "#F8FAFC"
INPUT_BG = "#F8FAFC"

FONT = "Microsoft YaHei UI"
MONO = "Consolas"


def F(size=10, weight="normal", family=None):
    return (family or FONT, size, weight)


# ---------------- 基础绘制 ----------------
def round_rect(cv, x1, y1, x2, y2, r, **kw):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [
        x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
        x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
        x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
    ]
    return cv.create_polygon(pts, smooth=True, splinesteps=24, **kw)


def setup_styles(root):
    """同时兼容 ttkbootstrap 窗口与测试用的普通 tk.Tk。"""
    try:
        root.configure(bg=BG)
    except Exception:
        pass
    style = getattr(root, "style", None)
    if style is None:
        style = ttk.Style(root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
    try:
        root.style = style
    except Exception:
        pass

    def cfg(name, **kw):
        try:
            style.configure(name, **kw)
        except Exception:
            pass

    base_btn = dict(font=F(10), padding=(12, 6), borderwidth=0, focuscolor="")
    cfg("TButton", **base_btn)
    cfg("Outline.TButton", **base_btn)
    cfg("secondary.Outline.TButton", **base_btn)
    cfg("primary.Outline.TButton", **base_btn)
    cfg("Accent.TButton", font=F(10, "bold"), padding=(16, 7), borderwidth=0, focuscolor="")
    cfg("primary.TButton", font=F(11, "bold"), padding=(22, 9), borderwidth=0, focuscolor="")
    cfg("AccentOutline.TButton", font=F(10, "bold"), padding=(15, 7), borderwidth=0, focuscolor="")
    cfg("secondary.TButton", **base_btn)
    cfg("Danger.TButton", font=F(10), padding=(12, 6), borderwidth=0, focuscolor="")
    cfg("danger.TButton", font=F(10), padding=(12, 6), borderwidth=0, focuscolor="")
    cfg("Small.TButton", font=F(9), padding=(8, 3), borderwidth=0, focuscolor="")
    cfg("secondary.Outline.TMenubutton", font=F(10), padding=(12, 6), borderwidth=0)
    cfg("primary.TMenubutton", font=F(10, "bold"), padding=(22, 9), borderwidth=0)
    cfg("TCombobox", font=F(10), padding=4)
    cfg("TEntry", font=F(10), padding=4)
    cfg("TCheckbutton", font=F(10))

    # 分段方向组：去掉圆形单选指示器，做成扁平分段按钮
    try:
        style.layout("Seg.TRadiobutton", [
            ("Radiobutton.padding", {"sticky": "nswe", "children": [
                ("Radiobutton.label", {"sticky": "nswe"})]})])
        style.layout("SegOn.TRadiobutton", [
            ("Radiobutton.padding", {"sticky": "nswe", "children": [
                ("Radiobutton.label", {"sticky": "nswe"})]})])
    except Exception:
        pass
    cfg("Seg.TRadiobutton", font=F(10), padding=(14, 7), background="#F1F5F9",
        foreground="#475569", borderwidth=0, relief="flat", anchor="center")
    cfg("SegOn.TRadiobutton", font=F(10, "bold"), padding=(14, 7), background=PRIMARY,
        foreground="#FFFFFF", borderwidth=0, relief="flat", anchor="center")
    try:
        style.map("Seg.TRadiobutton",
                  background=[("disabled", "#EEF2F7"), ("active", "#E2E8F0"),
                              ("!disabled", "#F1F5F9")],
                  foreground=[("disabled", "#94A3B8"), ("!disabled", "#475569")])
        style.map("SegOn.TRadiobutton",
                  background=[("disabled", "#CBD5E1"), ("!disabled", PRIMARY)],
                  foreground=[("disabled", "#FFFFFF"), ("!disabled", "#FFFFFF")])
    except Exception:
        pass

    # 表格：深色表头 + 浅色行 + 40px 行高
    cfg("Treeview", font=F(10), rowheight=30, background=CARD, fieldbackground=CARD,
        foreground=TEXT, borderwidth=0, relief="flat")
    cfg("Treeview.Heading", font=F(9, "bold"), background=HEADER_BG,
        foreground="#FFFFFF", relief="flat", borderwidth=0, padding=(8, 7))
    try:
        style.map("Treeview.Heading",
                  background=[("active", "#334155"), ("!active", HEADER_BG)],
                  foreground=[("!active", "#FFFFFF")])
        style.map("Treeview",
                  background=[("selected", PRIMARY_SOFT)],
                  foreground=[("selected", TEXT)])
    except Exception:
        pass

    # 进度条
    cfg("Accent.Horizontal.TProgressbar", troughcolor="#E2E8F0",
        background=PRIMARY, borderwidth=0, thickness=10)
    try:
        style.configure("Bootstrap.Horizontal.TProgressbar", troughcolor="#E2E8F0",
                        background=PRIMARY, borderwidth=0)
    except Exception:
        pass


# ---------------- 通用部件 ----------------
class Card(tk.Canvas):
    """统一圆角白卡片：Canvas 画圆角底与描边，内部放普通 Frame。"""

    def __init__(self, parent, bg=BG, padx=16, pady=12, radius=12,
                 card_bg=CARD, border=BORDER, **kw):
        super().__init__(parent, bg=bg, highlightthickness=0, bd=0, height=10, **kw)
        self.card_bg = card_bg
        self.border = border
        self.radius = radius
        self.padx = padx
        self.pady = pady
        self._last_h = 0
        self.inner = tk.Frame(self, bg=card_bg)
        self._win = self.create_window(padx, pady, anchor="nw", window=self.inner)
        self.bind("<Configure>", self._on_canvas_cfg)
        self.inner.bind("<Configure>", self._on_inner_cfg)
        self.bind("<Map>", lambda e: self.after_idle(self._sync))
        self.inner.bind("<Map>", lambda e: self.after_idle(self._sync))
        # Canvas 窗口子控件首次布局不一定触发内部 Configure，主动延时同步一次高度
        self.after(30, self._sync)
        self.after(180, self._sync)

    def _on_canvas_cfg(self, e):
        self.itemconfigure(self._win, width=max(10, e.width - 2 * self.padx))
        self._redraw()
        self.after_idle(self._sync)

    def _sync(self):
        self._on_inner_cfg()

    def _on_inner_cfg(self, e=None):
        h = max(20, self.inner.winfo_reqheight() + 2 * self.pady)
        changed = abs(h - self._last_h) > 0.5
        if changed:
            self._last_h = h
            self.configure(height=h)
        self._redraw()
        if changed:
            self.after(20, self._redraw)

    def _redraw(self):
        w = self.winfo_width()
        h = self.winfo_height()
        self.delete("cardbg")
        if w > 8 and h > 8:
            round_rect(self, 1, 1, w - 1, h - 1, self.radius,
                       fill=self.card_bg, outline=self.border, width=1, tags=("cardbg",))
            self.tag_lower("cardbg")


class Pill(tk.Canvas):
    """圆角彩色标签（支持动态更新文字与颜色）。"""

    def __init__(self, parent, text="", fg=PRIMARY, bg=PRIMARY_SOFT,
                 parent_bg=CARD, size=9, bold=True):
        self._fg = fg
        self._bg = bg
        self._size = size
        self._bold = bold
        self._parent_bg = parent_bg
        self._fnt = tkfont.Font(family=FONT, size=size, weight="bold" if bold else "normal")
        w = max(30, self._fnt.measure(text) + 18)
        super().__init__(parent, width=w, height=22, bg=parent_bg,
                         highlightthickness=0, bd=0)
        self.set_text(text, fg, bg)

    def set_text(self, text, fg=None, bg=None):
        if fg is not None:
            self._fg = fg
        if bg is not None:
            self._bg = bg
        self.delete("all")
        w = max(30, self._fnt.measure(text) + 18)
        self.configure(width=w)
        round_rect(self, 0.5, 0.5, w - 0.5, 21.5, 11, fill=self._bg, outline=self._bg)
        self.create_text(w / 2, 11, text=text, fill=self._fg, font=self._fnt)


class Toggle(tk.Canvas):
    """设置页/选项里的现代开关。"""

    def __init__(self, parent, var, bg=CARD, command=None):
        super().__init__(parent, width=42, height=22, bg=bg, highlightthickness=0, bd=0)
        self.var = var
        self.command = command
        self.bind("<Button-1>", self._click)
        try:
            self.var.trace_add("write", lambda *a: self._draw())
        except Exception:
            pass
        self._draw()

    def _click(self, _e=None):
        self.var.set(not bool(self.var.get()))
        if self.command:
            self.command()

    def _draw(self):
        try:
            self.delete("all")
            on = bool(self.var.get())
            track = PRIMARY if on else "#CBD5E1"
            round_rect(self, 1, 1, 41, 21, 10, fill=track, outline=track)
            x = 31 if on else 11
            self.create_oval(x - 8, 3, x + 8, 19, fill="#FFFFFF", outline="")
        except Exception:
            pass


class ScrollArea(tk.Frame):
    """内容区滚动容器：内容未超出时隐藏滚动条，展开选项/日志超出后可滚动。"""

    def __init__(self, parent, bg=BG):
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vsb = tk.Scrollbar(self, orient="vertical", command=self.canvas.yview,
                                width=8, troughcolor=bg, bg="#CBD5E1",
                                activebackground="#94A3B8", relief="flat", bd=0)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", lambda e: self._update())
        self.canvas.bind("<Configure>", self._on_canvas_cfg)
        try:
            self.canvas.bind_all("<MouseWheel>", self._on_wheel)
        except Exception:
            pass
        self._sb_visible = False

    def _on_canvas_cfg(self, e):
        self.canvas.itemconfigure(self._win, width=max(10, e.width))
        self._update()

    def _update(self):
        try:
            h = self.inner.winfo_reqheight()
            w = self.canvas.winfo_width()
            ch = self.canvas.winfo_height()
            self.canvas.configure(scrollregion=(0, 0, w, max(h, ch)))
            need = h > ch + 1
            if need != self._sb_visible:
                self._sb_visible = need
                if need:
                    self.vsb.pack(side="right", fill="y")
                else:
                    self.vsb.pack_forget()
                    self.canvas.yview_moveto(0)
        except Exception:
            pass

    def _on_wheel(self, e):
        if not self._sb_visible:
            return
        try:
            self.canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
        except Exception:
            pass


class SegmentGroup(tk.Frame):
    """分段方向组（实际用 ttk.Radiobutton 去掉圆形指示器，保持既有逻辑接口）。"""

    def __init__(self, parent, options, variable, command=None, radios=None, bg=CARD):
        super().__init__(parent, bg="#F1F5F9", highlightthickness=1,
                         highlightbackground=BORDER)
        self.variable = variable
        self.command = command
        self.radios = radios if radios is not None else {}
        self.options = list(options)
        for key, title in self.options:
            rb = ttk.Radiobutton(self, text=title, value=key, variable=variable,
                                 command=command, style="Seg.TRadiobutton", cursor="hand2")
            rb.pack(side="left", padx=3, pady=3)
            self.radios[key] = rb
        try:
            self._trace = variable.trace_add("write", lambda *a: self.refresh())
        except Exception:
            self._trace = None
        self.refresh()

    def refresh(self, *_a):
        cur = None
        try:
            cur = self.variable.get()
        except Exception:
            pass
        for key, rb in self.radios.items():
            try:
                rb.configure(style=("SegOn.TRadiobutton" if key == cur else "Seg.TRadiobutton"))
            except Exception:
                pass


# ---------------- 按钮 / 输入 / 布局辅助 ----------------
def _toplevel(widget):
    try:
        return widget.winfo_toplevel()
    except Exception:
        return None


def _is_bootstrap(widget):
    top = _toplevel(widget)
    return top is not None and hasattr(top, "style") and getattr(top, "_uik_bootstrap", False)


def make_button(parent, text, bootstyle="secondary.Outline", command=None, **kw):
    """有 ttkbootstrap 窗口时用 tb.Button；测试的普通 tk.Tk 退回 ttk.Button。"""
    if _is_bootstrap(parent):
        return tb.Button(parent, text=text, bootstyle=bootstyle,
                         command=command or (lambda: None), cursor="hand2", **kw)
    style = {
        "primary": "Accent.TButton",
        "primary.Outline": "AccentOutline.TButton",
        "secondary.Outline": "Outline.TButton",
        "secondary": "TButton",
        "danger": "Danger.TButton",
        "danger.Outline": "Danger.TButton",
    }.get(bootstyle, "TButton")
    return ttk.Button(parent, text=text, style=style, command=command or (lambda: None), **kw)


def make_entry(parent, textvariable=None, text="", width=18, bg=INPUT_BG):
    e = tk.Entry(parent, font=F(10), bg=bg, fg=TEXT, relief="flat",
                 highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY,
                 insertbackground=TEXT, width=width)
    if textvariable is not None:
        e.configure(textvariable=textvariable)
    elif text:
        e.insert(0, text)
    return e


def make_page_header(parent, title, subtitle):
    head = tk.Frame(parent, bg=BG)
    head.pack(fill="x", pady=(0, 12))
    left = tk.Frame(head, bg=BG)
    left.pack(side="left")
    tk.Label(left, text=title, bg=BG, fg=TEXT, font=F(17, "bold")).pack(anchor="w")
    tk.Label(left, text=subtitle, bg=BG, fg=MUTED, font=F(9)).pack(anchor="w", pady=(2, 0))
    right = tk.Frame(head, bg=BG)
    right.pack(side="right", anchor="e")
    return head, right


def card_title(card_or_parent, title, desc="", right=None):
    inner = card_or_parent.inner if hasattr(card_or_parent, "inner") else card_or_parent
    head = tk.Frame(inner, bg=CARD)
    head.pack(fill="x", pady=(0, 8))
    tk.Label(head, text=title, bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
    if desc:
        tk.Label(head, text=desc, bg=CARD, fg=SUBTLE, font=F(8)).pack(
            side="left", padx=(10, 0), pady=3)
    if right is not None:
        return head
    return head


def metric_row(parent, items):
    """动态指标卡。items: [dict(title, var, unit, sub_var, accent)]，返回 (row, widgets)。"""
    row = tk.Frame(parent, bg=BG)
    row.pack(fill="x", pady=(0, 12))
    widgets = []
    for i, it in enumerate(items):
        row.grid_columnconfigure(i, weight=1, uniform="metric")
        c = Card(row, padx=16, pady=10)
        c.grid(row=0, column=i, sticky="nsew",
               padx=(0 if i == 0 else 6, 0 if i == len(items) - 1 else 6))
        top = tk.Frame(c.inner, bg=CARD)
        top.pack(fill="x")
        tk.Label(top, text=it["title"], bg=CARD, fg=MUTED, font=F(9)).pack(side="left")
        dot = tk.Canvas(top, width=8, height=8, bg=CARD, highlightthickness=0)
        dot.create_oval(1, 1, 7, 7, fill=it.get("accent", PRIMARY), outline="")
        dot.pack(side="right", pady=3)
        valf = tk.Frame(c.inner, bg=CARD)
        valf.pack(fill="x", pady=(4, 0))
        val_lbl = tk.Label(valf, textvariable=it["var"], bg=CARD, fg=TEXT, font=F(20, "bold"))
        val_lbl.pack(side="left")
        if it.get("unit"):
            tk.Label(valf, text=" " + it["unit"], bg=CARD, fg=MUTED, font=F(9)).pack(
                side="left", anchor="s", pady=(0, 5))
        sub_lbl = None
        if it.get("sub_var") is not None:
            sub_lbl = tk.Label(c.inner, textvariable=it["sub_var"], bg=CARD,
                               fg=it.get("sub_fg", it.get("accent", PRIMARY)), font=F(8))
            sub_lbl.pack(anchor="w", pady=(2, 0))
        widgets.append({"card": c, "dot": dot, "value": val_lbl, "sub": sub_lbl,
                        "accent": it.get("accent", PRIMARY)})
    return row, widgets


def var_field_block(parent, label, var, unit="", row=0, col=0, width=10, step=1.0,
                    decimals=0, padx=(0, 12), pady=(0, 10), bg=CARD, hint="",
                    hint_fg=DANGER):
    """带 − / + 步进按钮的数字/文本输入块，直接绑定现有 StringVar。"""
    wrap = tk.Frame(parent, bg=bg)
    wrap.grid(row=row, column=col, sticky="ew", padx=padx, pady=pady)
    top = tk.Frame(wrap, bg=bg)
    top.pack(fill="x", pady=(0, 4))
    tk.Label(top, text=label, bg=bg, fg=MUTED, font=F(9)).pack(side="left")
    if hint:
        tk.Label(top, text=hint, bg=bg, fg=hint_fg, font=F(8)).pack(side="left", padx=(6, 0))
    box = tk.Frame(wrap, bg=INPUT_BG, highlightthickness=1, highlightbackground=BORDER,
                   highlightcolor=PRIMARY)
    box.pack(fill="x")

    def _fmt(v):
        if decimals <= 0:
            return str(int(round(v)))
        txt = f"{v:.{decimals}f}".rstrip("0").rstrip(".")
        return txt or "0"

    def _step(delta):
        try:
            cur = float(str(var.get()).strip() or 0)
            var.set(_fmt(cur + delta))
        except Exception:
            pass

    entry = tk.Entry(box, textvariable=var, font=F(10), bg=INPUT_BG, fg=TEXT, relief="flat",
                     bd=0, highlightthickness=0, width=max(4, width), insertbackground=TEXT)
    entry.pack(side="left", fill="x", expand=True, padx=(8, 4), pady=6)
    if unit:
        tk.Label(box, text=unit, bg=INPUT_BG, fg=SUBTLE, font=F(9)).pack(side="right", padx=(2, 4))
    if step:
        for txt, delta in (("+", step), ("−", -step)):
            b = tk.Button(box, text=txt, font=F(9), bg="#E9EEF5", fg="#475569",
                          relief="flat", bd=0, width=2, cursor="hand2",
                          activebackground="#DDE5F0", command=lambda d=delta: _step(d))
            b.pack(side="right", fill="y")
    return wrap


def inline_field(parent, label, widget, bg=CARD):
    wrap = tk.Frame(parent, bg=bg)
    tk.Label(wrap, text=label, bg=bg, fg=MUTED, font=F(9)).pack(side="left", padx=(0, 6))
    widget.configure(bg=INPUT_BG) if isinstance(widget, tk.Entry) else None
    widget.pack(side="left", ipady=4)
    return wrap


def pill_label(parent, text="", fg=SUCCESS, bg=SUCCESS_SOFT, parent_bg=CARD, size=9):
    lb = tk.Label(parent, text=text, bg=bg, fg=fg, font=F(size, "bold"), padx=9, pady=2)
    return lb


def show_toast(root, msg, kind="info", ms=2200):
    """右上角轻提示；同一时间只保留一个。"""
    palettes = {
        "info": (PRIMARY, PRIMARY_SOFT),
        "success": (SUCCESS, SUCCESS_SOFT),
        "warn": (WARNING, WARNING_SOFT),
        "error": (DANGER, DANGER_SOFT),
    }
    fg, bg = palettes.get(kind, palettes["info"])
    try:
        old = getattr(root, "_uik_toast", None)
        if old is not None and old.winfo_exists():
            old.destroy()
    except Exception:
        pass
    try:
        top = tk.Toplevel(root)
        top.overrideredirect(True)
        top.attributes("-topmost", True)
        root._uik_toast = top
        w, h = 330, 44
        x = root.winfo_rootx() + max(20, root.winfo_width() - w - 24)
        y = root.winfo_rooty() + 76
        top.geometry(f"{w}x{h}+{x}+{y}")
        fr = tk.Frame(top, bg=bg, highlightthickness=1, highlightbackground=fg)
        fr.pack(fill="both", expand=True)
        tk.Label(fr, text="●", bg=bg, fg=fg, font=F(9)).pack(side="left", padx=(12, 6))
        tk.Label(fr, text=msg, bg=bg, fg=fg, font=F(9, "bold")).pack(side="left")
        top.after(ms, top.destroy)
    except Exception:
        pass