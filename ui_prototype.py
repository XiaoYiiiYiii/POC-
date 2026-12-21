# -*- coding: utf-8 -*-
"""POC 出入库助手 — ttkbootstrap 静态界面原型（仅界面层，不接任何业务/POC 逻辑）。

用途：先确认视觉风格与布局，确认后再把 poc_assistant.py 的现有功能逐项接回。
运行：
    E:\\Python312\\python.exe ui_prototype.py
截图（自动逐页保存）：
    E:\\Python312\\python.exe ui_prototype.py --shots ui_preview
"""
import os
import sys
import time
import tkinter as tk
from tkinter import ttk, messagebox, font as tkfont

import ttkbootstrap as tb
from PIL import ImageGrab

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
    """圆角彩色标签。"""

    def __init__(self, parent, text, fg=PRIMARY, bg=PRIMARY_SOFT,
                 parent_bg=CARD, size=9, bold=True):
        fnt = tkfont.Font(family=FONT, size=size, weight="bold" if bold else "normal")
        w = fnt.measure(text) + 18
        h = 22
        super().__init__(parent, width=w, height=h, bg=parent_bg,
                         highlightthickness=0, bd=0)
        round_rect(self, 0.5, 0.5, w - 0.5, h - 0.5, 11, fill=bg, outline=bg)
        self.create_text(w / 2, h / 2, text=text, fill=fg, font=fnt)


class Toggle(tk.Canvas):
    """设置页/选项里的现代开关。"""

    def __init__(self, parent, var, bg=CARD, command=None):
        super().__init__(parent, width=42, height=22, bg=bg, highlightthickness=0, bd=0)
        self.var = var
        self.command = command
        self.bind("<Button-1>", self._click)
        self.var.trace_add("write", lambda *a: self._draw())
        self._draw()

    def _click(self, _e=None):
        self.var.set(not bool(self.var.get()))
        if self.command:
            self.command()

    def _draw(self):
        self.delete("all")
        on = bool(self.var.get())
        track = PRIMARY if on else "#CBD5E1"
        round_rect(self, 1, 1, 41, 21, 10, fill=track, outline=track)
        x = 31 if on else 11
        self.create_oval(x - 8, 3, x + 8, 19, fill="#FFFFFF", outline="")


class Progress(tk.Canvas):
    """圆角进度条。"""

    def __init__(self, parent, value=58, height=10, bg=CARD, color=PRIMARY):
        super().__init__(parent, height=height, bg=bg, highlightthickness=0, bd=0)
        self.value = value
        self.color = color
        self.bind("<Configure>", lambda e: self._draw())

    def _draw(self):
        self.delete("all")
        w = max(self.winfo_width(), 20)
        h = self.winfo_height()
        round_rect(self, 0, 0, w, h, h / 2, fill="#E2E8F0", outline="")
        fw = max(h, w * max(0, min(100, self.value)) / 100)
        round_rect(self, 0, 0, fw, h, h / 2, fill=self.color, outline="")


class RichTable(tk.Frame):
    """深色表头 + 斑马纹表格。列配置支持普通 / 数字右对齐 / 等宽 / 彩色标签。"""

    def __init__(self, parent, columns, rows, row_h=38, header_h=34, bg=CARD):
        super().__init__(parent, bg=bg)
        self.columns = columns
        self.row_h = row_h
        self.header_h = header_h
        self.bg = bg
        self._build(rows)

    def _configure_cols(self, frame):
        for i, c in enumerate(self.columns):
            frame.grid_columnconfigure(i, minsize=c.get("min", 50),
                                       weight=c.get("weight", 0))

    def _cell(self, parent, col, val, bg):
        cell = tk.Frame(parent, bg=bg)
        cell.grid_rowconfigure(0, weight=1)
        anchor = col.get("anchor", "w")
        kind = col.get("kind", "text")
        if kind == "pill":
            if isinstance(val, (tuple, list)):
                txt, fg, pbg = val
            else:
                txt, fg, pbg = str(val), PRIMARY, PRIMARY_SOFT
            p = Pill(cell, txt, fg=fg, bg=pbg, parent_bg=bg, size=9)
            if anchor == "e":
                p.grid(row=0, column=0, sticky="e", padx=10)
            elif anchor == "center":
                p.grid(row=0, column=0, padx=10)
            else:
                p.grid(row=0, column=0, sticky="w", padx=10)
        else:
            fnt = F(10, family=MONO) if kind == "mono" else F(10)
            fg = TEXT
            if kind == "num":
                anchor = "e"
            lbl = tk.Label(cell, text=val, bg=bg, fg=fg, font=fnt, anchor=anchor)
            if anchor == "e":
                lbl.grid(row=0, column=0, sticky="e", padx=10)
            elif anchor == "center":
                lbl.grid(row=0, column=0, padx=10)
            else:
                lbl.grid(row=0, column=0, sticky="ew", padx=10)
        return cell

    def _build(self, rows):
        head = tk.Frame(self, bg=HEADER_BG, height=self.header_h)
        head.pack(fill="x")
        head.pack_propagate(False)
        self._configure_cols(head)
        for i, c in enumerate(self.columns):
            anchor = c.get("anchor", "w")
            if anchor == "num":
                anchor = "e"
            lbl = tk.Label(head, text=c.get("title", ""), bg=HEADER_BG, fg="#FFFFFF",
                           font=F(9, "bold"), anchor=anchor)
            if anchor == "e":
                lbl.grid(row=0, column=i, sticky="e", padx=10, pady=8)
            elif anchor == "center":
                lbl.grid(row=0, column=i, padx=10, pady=8)
            else:
                lbl.grid(row=0, column=i, sticky="ew", padx=10, pady=8)
        for idx, row in enumerate(rows):
            rbg = self.bg if idx % 2 == 0 else ROW_ALT
            rf = tk.Frame(self, bg=rbg, height=self.row_h)
            rf.pack(fill="x")
            rf.pack_propagate(False)
            self._configure_cols(rf)
            for i, c in enumerate(self.columns):
                cell = self._cell(rf, c, row[i], rbg)
                cell.grid(row=0, column=i, sticky="nsew")
            if idx < len(rows) - 1:
                tk.Frame(self, bg=BORDER_SOFT, height=1).pack(fill="x")


# ---------------- 通用页面部件 ----------------
def make_button(parent, text, bootstyle="secondary.Outline", command=None, **kw):
    b = tb.Button(parent, text=text, bootstyle=bootstyle, command=command or (lambda: None),
                  cursor="hand2", **kw)
    return b


def make_entry(parent, text="", width=18, bg=CARD):
    e = tk.Entry(parent, font=F(10), bg=INPUT_BG, fg=TEXT, relief="flat",
                 highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY,
                 insertbackground=TEXT, width=width)
    e.insert(0, text)
    return e


def field_block(parent, label, value, unit="", col=0, row=0, width=14, spin=False,
                spin_range=None, padx=(0, 10)):
    wrap = tk.Frame(parent, bg=CARD)
    wrap.grid(row=row, column=col, sticky="ew", padx=padx, pady=(0, 10))
    tk.Label(wrap, text=label, bg=CARD, fg=MUTED, font=F(9)).pack(anchor="w", pady=(0, 4))
    box = tk.Frame(wrap, bg=INPUT_BG, highlightthickness=1, highlightbackground=BORDER,
                   highlightcolor=PRIMARY)
    box.pack(fill="x")
    e = tk.Entry(box, font=F(10), bg=INPUT_BG, fg=TEXT, relief="flat", bd=0,
                 highlightthickness=0, width=max(4, width - 2), insertbackground=TEXT)
    e.insert(0, str(value))
    e.pack(side="left", fill="x", expand=True, padx=(8, 4), pady=6)
    if unit:
        tk.Label(box, text=unit, bg=INPUT_BG, fg=SUBTLE, font=F(9)).pack(side="right", padx=(2, 6))
    if spin:
        def step(delta):
            try:
                v = float(str(e.get()).strip() or 0) + delta
                txt = str(int(v)) if abs(v - int(v)) < 1e-9 and "." not in str(value) else f"{v:.2f}"
                e.delete(0, "end")
                e.insert(0, txt)
            except ValueError:
                pass
        for txt, delta in (("+", 1), ("−", -1)):
            b = tk.Button(box, text=txt, font=F(9), bg="#E9EEF5", fg="#475569",
                          relief="flat", bd=0, width=2, cursor="hand2",
                          activebackground="#DDE5F0", command=lambda d=delta: step(d))
            b.pack(side="right", fill="y")
    return wrap


def inline_field(parent, label, value, width=16, bg=CARD):
    wrap = tk.Frame(parent, bg=bg)
    tk.Label(wrap, text=label, bg=bg, fg=MUTED, font=F(9)).pack(side="left", padx=(0, 6))
    e = make_entry(wrap, value, width=width, bg=bg)
    e.configure(bg=INPUT_BG)
    e.pack(side="left", ipady=4)
    return wrap


def page_header(parent, title, subtitle, actions=None, menu_builder=None):
    head = tk.Frame(parent, bg=BG)
    head.pack(fill="x", pady=(0, 12))
    left = tk.Frame(head, bg=BG)
    left.pack(side="left")
    tk.Label(left, text=title, bg=BG, fg=TEXT, font=F(17, "bold")).pack(anchor="w")
    tk.Label(left, text=subtitle, bg=BG, fg=MUTED, font=F(9)).pack(anchor="w", pady=(2, 0))
    right = tk.Frame(head, bg=BG)
    right.pack(side="right", anchor="e")
    if menu_builder:
        mb = menu_builder(right)
        mb.pack(side="left", padx=(0, 8), pady=4)
    for text, bs, cmd in reversed(actions or []):
        b = make_button(right, text, bs, cmd)
        b.pack(side="right", padx=(8, 0), pady=4)
    return head


def metric_cards(parent, items):
    row = tk.Frame(parent, bg=BG)
    row.pack(fill="x", pady=(0, 12))
    for i, (title, value, unit, sub, accent) in enumerate(items):
        row.grid_columnconfigure(i, weight=1, uniform="metric")
        c = Card(row, padx=16, pady=10)
        c.grid(row=0, column=i, sticky="nsew",
               padx=(0 if i == 0 else 6, 0 if i == len(items) - 1 else 6))
        top = tk.Frame(c.inner, bg=CARD)
        top.pack(fill="x")
        tk.Label(top, text=title, bg=CARD, fg=MUTED, font=F(9)).pack(side="left")
        dot = tk.Canvas(top, width=8, height=8, bg=CARD, highlightthickness=0)
        dot.create_oval(1, 1, 7, 7, fill=accent, outline="")
        dot.pack(side="right", pady=3)
        valf = tk.Frame(c.inner, bg=CARD)
        valf.pack(fill="x", pady=(4, 0))
        tk.Label(valf, text=value, bg=CARD, fg=TEXT, font=F(20, "bold")).pack(side="left")
        if unit:
            tk.Label(valf, text=" " + unit, bg=CARD, fg=MUTED, font=F(9)).pack(side="left", anchor="s", pady=(0, 5))
        if sub:
            tk.Label(c.inner, text=sub, bg=CARD, fg=accent, font=F(8)).pack(anchor="w", pady=(2, 0))
    return row


class Segmented(tk.Frame):
    """单据方向分段按钮组（不是一排圆形单选框）。"""

    def __init__(self, parent, options, selected=0, on_change=None, bg=CARD):
        super().__init__(parent, bg="#F1F5F9", highlightthickness=1,
                         highlightbackground=BORDER)
        self.var = tk.IntVar(value=selected)
        self.buttons = []
        self.on_change = on_change
        for i, txt in enumerate(options):
            b = tk.Button(self, text=txt, font=F(10), bd=0, relief="flat",
                          cursor="hand2", padx=16, pady=7,
                          command=lambda i=i: self.select(i))
            b.pack(side="left", padx=3, pady=3)
            self.buttons.append(b)
        self.select(selected, fire=False)

    def select(self, idx, fire=True):
        self.var.set(idx)
        for i, b in enumerate(self.buttons):
            if i == idx:
                b.configure(bg=PRIMARY, fg="#FFFFFF", activebackground=PRIMARY_DARK,
                            activeforeground="#FFFFFF", font=F(10, "bold"))
            else:
                b.configure(bg="#F1F5F9", fg="#475569", activebackground="#E2E8F0",
                            activeforeground=TEXT, font=F(10))
        if fire and self.on_change:
            self.on_change(idx)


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
        self.canvas.bind_all("<MouseWheel>", self._on_wheel)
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


class App:
    def __init__(self, root):
        self.root = root
        self.root.title("POC 出入库助手 · 界面预览（静态原型）")
        self.root.configure(bg=BG)
        self.root.geometry("1500x960+80+40")
        self.root.minsize(1280, 820)
        self._toast = None
        self.pages = {}
        self.nav_items = {}
        self.current_page = None

        self._setup_styles()
        self._build_shell()
        self._build_pages()
        self.show_page("entry")

    def _setup_styles(self):
        s = self.root.style
        for name, opts in {
            "primary.TButton": dict(font=F(11, "bold"), padding=(22, 9)),
            "secondary.Outline.TButton": dict(font=F(10), padding=(14, 7)),
            "primary.Outline.TButton": dict(font=F(10), padding=(14, 7)),
            "secondary.TButton": dict(font=F(10), padding=(14, 7)),
            "secondary.Outline.TMenubutton": dict(font=F(10), padding=(14, 7)),
            "primary.TMenubutton": dict(font=F(10, "bold"), padding=(22, 9)),
        }.items():
            try:
                s.configure(name, **opts)
            except Exception:
                pass

    # ---------------- 外壳 ----------------
    def _build_shell(self):
        main = tk.Frame(self.root, bg=BG)
        main.pack(fill="both", expand=True)

        status = tk.Frame(self.root, bg=CARD, height=30)
        status.pack(side="bottom", fill="x")
        tk.Frame(self.root, bg=BORDER, height=1).pack(side="bottom", fill="x")
        self._build_statusbar(status)

        # 左侧导航
        nav = tk.Frame(main, bg=CARD, width=220)
        nav.pack(side="left", fill="y")
        nav.pack_propagate(False)
        tk.Frame(main, bg=BORDER, width=1).pack(side="left", fill="y")
        self._build_nav(nav)

        # 右侧
        right = tk.Frame(main, bg=BG)
        right.pack(side="left", fill="both", expand=True)
        topbar = tk.Frame(right, bg=CARD, height=64)
        topbar.pack(fill="x")
        topbar.pack_propagate(False)
        self._build_topbar(topbar)
        tk.Frame(right, bg=BORDER, height=1).pack(fill="x")

        logwrap = tk.Frame(right, bg=BG)
        logwrap.pack(side="bottom", fill="x", padx=18, pady=(0, 8))
        self._build_logbar(logwrap)

        self.scroll = ScrollArea(right, bg=BG)
        self.scroll.pack(fill="both", expand=True, padx=18, pady=(12, 8))
        self.content = self.scroll.inner

    def _build_nav(self, nav):
        brand = tk.Frame(nav, bg=CARD, height=66)
        brand.pack(fill="x")
        brand.pack_propagate(False)
        logo = tk.Canvas(brand, width=36, height=36, bg=CARD, highlightthickness=0)
        round_rect(logo, 1, 1, 35, 35, 10, fill=PRIMARY, outline=PRIMARY)
        logo.create_text(18, 18, text="P", fill="#FFFFFF", font=F(15, "bold"))
        logo.pack(side="left", padx=(16, 10), pady=15)
        bt = tk.Frame(brand, bg=CARD)
        bt.pack(side="left")
        tk.Label(bt, text="POC 出入库助手", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(anchor="w")
        tk.Label(bt, text="v3.1.2 · 本地版", bg=CARD, fg=SUBTLE, font=F(8)).pack(anchor="w", pady=(2, 0))

        tk.Frame(nav, bg=BORDER_SOFT, height=1).pack(fill="x", padx=14, pady=(0, 8))

        items = [
            ("entry", "⇄", "出入库录入"),
            ("balance", "▤", "结存对账"),
            ("weight", "⚖", "定重校验"),
            ("request", "▥", "申请单核对"),
            ("auto", "⚡", "一键自动化"),
        ]
        for key, icon, label in items:
            self._nav_row(nav, key, icon, label)

        bottom = tk.Frame(nav, bg=CARD)
        bottom.pack(side="bottom", fill="x", pady=(0, 10))

        info = tk.Frame(bottom, bg="#F8FAFC", highlightthickness=1, highlightbackground=BORDER_SOFT)
        info.pack(fill="x", padx=12, pady=(0, 8))
        tk.Label(info, text="云端同步", bg="#F8FAFC", fg=MUTED, font=F(8)).pack(anchor="w", padx=10, pady=(8, 0))
        row = tk.Frame(info, bg="#F8FAFC")
        row.pack(fill="x", padx=10, pady=(3, 8))
        dot = tk.Canvas(row, width=8, height=8, bg="#F8FAFC", highlightthickness=0)
        dot.create_oval(1, 1, 7, 7, fill=SUCCESS, outline="")
        dot.pack(side="left", pady=4)
        tk.Label(row, text="fver 14919 · 已同步", bg="#F8FAFC", fg=SUCCESS, font=F(8)).pack(side="left", padx=(5, 0))

        tk.Frame(bottom, bg=BORDER_SOFT, height=1).pack(fill="x", padx=14, pady=(0, 6))
        self._nav_row(bottom, "settings", "⚙", "设置")

    def _nav_row(self, parent, key, icon, label):
        row = tk.Frame(parent, bg=CARD, height=44, cursor="hand2")
        row.pack(fill="x", padx=12, pady=2)
        row.pack_propagate(False)
        bar = tk.Frame(row, bg=CARD, width=3)
        bar.pack(side="left", fill="y")
        ic = tk.Label(row, text=icon, bg=CARD, fg=MUTED, font=F(12), width=2)
        ic.pack(side="left", padx=(8, 4))
        lb = tk.Label(row, text=label, bg=CARD, fg="#475569", font=F(10))
        lb.pack(side="left")
        for w in (row, bar, ic, lb):
            w.bind("<Button-1>", lambda e, k=key: self.show_page(k))
        self.nav_items[key] = (row, bar, ic, lb)

    def _build_topbar(self, bar):
        inner = tk.Frame(bar, bg=CARD)
        inner.pack(fill="both", expand=True, padx=18)
        tk.Label(inner, text="数据源", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(0, 8))
        path_box = tk.Frame(inner, bg=INPUT_BG, highlightthickness=1,
                            highlightbackground=BORDER, highlightcolor=PRIMARY)
        path_box.pack(side="left", pady=14)
        tk.Label(path_box, text="📁", bg=INPUT_BG, fg=MUTED, font=F(10)).pack(side="left", padx=(9, 5))
        e = tk.Entry(path_box, font=F(10), bg=INPUT_BG, fg=TEXT, relief="flat", bd=0,
                     highlightthickness=0, width=32, insertbackground=TEXT)
        e.insert(0, "D:/文件/库存")
        e.pack(side="left", padx=(0, 8), ipady=6)
        for txt in ("选文件…", "选目录…", "刷新最新表"):
            btn = make_button(inner, txt, "secondary.Outline",
                              lambda t=txt: self.toast(f"「{t}」为静态演示"))
            btn.pack(side="left", padx=(6, 0), pady=15)
        tk.Frame(inner, bg=BORDER, width=1, height=26).pack(side="left", padx=14, pady=19)
        cb = tb.Combobox(inner, values=["12月21日", "12月20日", "12月19日"], width=11,
                         state="readonly", font=F(10), bootstyle="secondary")
        cb.set("12月21日")
        cb.pack(side="left", pady=16)
        sync = tk.Frame(inner, bg=SUCCESS_SOFT)
        sync.pack(side="right", pady=17)
        tk.Label(sync, text="●", bg=SUCCESS_SOFT, fg=SUCCESS, font=F(8)).pack(side="left", padx=(9, 4), pady=4)
        tk.Label(sync, text="云端已同步 · fver 14919", bg=SUCCESS_SOFT, fg=SUCCESS,
                 font=F(9, "bold")).pack(side="left", padx=(0, 9), pady=4)

    def _build_statusbar(self, bar):
        inner = tk.Frame(bar, bg=CARD)
        inner.pack(fill="both", expand=True, padx=16)
        dot = tk.Canvas(inner, width=9, height=9, bg=CARD, highlightthickness=0)
        dot.create_oval(1, 1, 8, 8, fill=SUCCESS, outline="")
        dot.pack(side="left", pady=9)
        tk.Label(inner, text="POC 已连接", bg=CARD, fg=TEXT, font=F(9, "bold")).pack(side="left", padx=(6, 0))
        for txt in ("当前方向：采购+调拨入库（合并）", "业务日期：2026-12-21", "缓存占用：5.49 MB / 500 MB"):
            tk.Frame(inner, bg=BORDER, width=1, height=13).pack(side="left", padx=12)
            tk.Label(inner, text=txt, bg=CARD, fg=MUTED, font=F(9)).pack(side="left")
        tk.Label(inner, text="上次同步 11:17:27  ·  云端 fver 14919", bg=CARD, fg=SUBTLE,
                 font=F(8)).pack(side="right")

    def _build_logbar(self, wrap):
        card = Card(wrap, padx=14, pady=7, radius=10)
        card.pack(fill="x")
        self.log_card = card
        top = tk.Frame(card.inner, bg=CARD)
        top.pack(fill="x")
        tk.Label(top, text="日志", bg=CARD, fg=TEXT, font=F(10, "bold")).pack(side="left")
        dot = tk.Canvas(top, width=7, height=7, bg=CARD, highlightthickness=0)
        dot.create_oval(1, 1, 6, 6, fill=SUCCESS, outline="")
        dot.pack(side="left", padx=(8, 5))
        tk.Label(top, text="11:17:27  读取到 3 条，合计 114.00 件 / 84816.0（页签 12月21日）",
                 bg=CARD, fg=MUTED, font=F(9)).pack(side="left")
        self.log_expanded = False
        btns = tk.Frame(top, bg=CARD)
        btns.pack(side="right")
        for icon, tip, cmd in [
            ("📄", "打开日志", lambda: self.toast("已打开运行日志目录（静态演示）")),
            ("🧹", "清理日志", self._clean_logs),
            ("📦", "导出本次错误", lambda: self.toast("已导出本次错误包（静态演示）", "info")),
            ("📁", "打开缓存目录", lambda: self.toast("已打开缓存目录（静态演示）")),
        ]:
            b = tk.Button(btns, text=icon, font=F(9), bg="#F8FAFC", fg="#475569",
                          relief="flat", bd=0, highlightthickness=1,
                          highlightbackground=BORDER, cursor="hand2", width=3,
                          activebackground="#EFF6FF", command=cmd)
            b.pack(side="left", padx=3, ipady=2)
            self._tip(b, tip)
        self.log_toggle = tk.Button(btns, text="▴", font=F(9), bg=CARD, fg=MUTED,
                                    relief="flat", bd=0, cursor="hand2", width=2,
                                    activebackground="#F1F5F9", command=self._toggle_log)
        self.log_toggle.pack(side="left", padx=(4, 0))
        self._tip(self.log_toggle, "展开 / 收起日志")

        self.log_body = tk.Frame(card.inner, bg="#F8FAFC", highlightthickness=1,
                                 highlightbackground=BORDER_SOFT)
        self.log_lines = [
            "11:17:27  读取到 3 条，合计 114.00 件 / 84816.0（页签 12月21日）",
            "11:17:27  [启动] 仅读取本地 Excel 报表；未勾选『启动后自动连接 POC』，不连接 POC。",
            "11:17:19  数据源：云端最新副本「data/cloud_cache/华恒玻璃厂poy库存报表.xlsx」（fver 14919）",
            "11:16:31  已读取最新同步表（更新于 11:12:26，页签 12月21日）",
            "11:16:10  [读取完成] 『自动比对 POC』未勾选，未连接 POC；需要核对请手动点『比对 POC 已录』",
        ]

    def _toggle_log(self):
        self.log_expanded = not self.log_expanded
        if self.log_expanded:
            self.log_body.pack(fill="x", pady=(7, 0))
            for w in self.log_body.winfo_children():
                w.destroy()
            for i, line in enumerate(self.log_lines):
                tk.Label(self.log_body, text=line, bg="#F8FAFC", fg="#475569",
                         font=F(9), anchor="w").pack(fill="x", padx=10, pady=2 if i else (6, 2))
            self.log_toggle.configure(text="▾")
        else:
            self.log_body.pack_forget()
            self.log_toggle.configure(text="▴")
        try:
            self.log_card._on_inner_cfg()
            self.scroll._update()
        except Exception:
            pass

    def _clean_logs(self):
        if messagebox.askyesno("确认清理日志", "将清理 30 天前的旧日志并归档当前日志，是否继续？", parent=self.root):
            self.toast("日志已清理（静态演示）", "success")

    def _tip(self, widget, text):
        def enter(e):
            self.toast(text, "info")
        widget.bind("<Enter>", enter)

    # ---------------- 提示 ----------------
    def toast(self, msg, kind="info"):
        palettes = {
            "info": (PRIMARY, PRIMARY_SOFT),
            "success": (SUCCESS, SUCCESS_SOFT),
            "warn": (WARNING, WARNING_SOFT),
        }
        fg, bg = palettes.get(kind, palettes["info"])
        try:
            if self._toast is not None and self._toast.winfo_exists():
                self._toast.destroy()
        except Exception:
            pass
        top = tk.Toplevel(self.root)
        top.overrideredirect(True)
        top.attributes("-topmost", True)
        self._toast = top
        w, h = 330, 44
        x = self.root.winfo_rootx() + self.root.winfo_width() - w - 24
        y = self.root.winfo_rooty() + 76
        top.geometry(f"{w}x{h}+{x}+{y}")
        fr = tk.Frame(top, bg=bg, highlightthickness=1, highlightbackground=fg)
        fr.pack(fill="both", expand=True)
        tk.Label(fr, text="●", bg=bg, fg=fg, font=F(9)).pack(side="left", padx=(12, 6))
        tk.Label(fr, text=msg, bg=bg, fg=fg, font=F(9, "bold")).pack(side="left")
        top.after(1800, top.destroy)

    def make_more_menu(self, parent, entries=None):
        mb = tb.Menubutton(parent, text="更多操作 ▾", bootstyle="secondary.Outline",
                           cursor="hand2")
        menu = tk.Menu(mb, tearoff=0, font=F(10), bg=CARD, fg=TEXT,
                       activebackground=PRIMARY_SOFT, activeforeground=PRIMARY,
                       bd=1, relief="flat")
        for label, cmd in (entries or [
            ("重连 POC", lambda: self.toast("正在重连 POC（静态演示）")),
            ("清理多余明细", lambda: self.toast("已清理多余明细（静态演示）")),
            ("导出 CSV", lambda: self.toast("已导出 CSV（静态演示）", "success")),
            ("导出当前错误", lambda: self.toast("已导出错误包（静态演示）")),
            ("重置当前筛选", lambda: self.toast("筛选已重置（静态演示）")),
        ]):
            menu.add_command(label=label, command=cmd)
        mb["menu"] = menu
        return mb

    # ---------------- 页面切换 ----------------
    def show_page(self, key):
        if self.current_page == key:
            return
        for k, frame in self.pages.items():
            frame.pack_forget()
        frame = self.pages[key]
        frame.pack(fill="both", expand=True)
        self.current_page = key
        for k, (row, bar, ic, lb) in self.nav_items.items():
            if k == key:
                row.configure(bg=PRIMARY_SOFT)
                bar.configure(bg=PRIMARY)
                ic.configure(bg=PRIMARY_SOFT, fg=PRIMARY)
                lb.configure(bg=PRIMARY_SOFT, fg=PRIMARY, font=F(10, "bold"))
            else:
                row.configure(bg=CARD)
                bar.configure(bg=CARD)
                ic.configure(bg=CARD, fg=MUTED)
                lb.configure(bg=CARD, fg="#475569", font=F(10))
        try:
            self.log_card._on_inner_cfg()
            self.scroll._update()
        except Exception:
            pass

    def _new_page(self, key):
        f = tk.Frame(self.content, bg=BG)
        self.pages[key] = f
        return f

    def _build_pages(self):
        self._build_entry(self._new_page("entry"))
        self._build_balance(self._new_page("balance"))
        self._build_weight(self._new_page("weight"))
        self._build_request(self._new_page("request"))
        self._build_auto(self._new_page("auto"))
        self._build_settings(self._new_page("settings"))

    # ---------------- 1. 出入库录入 ----------------
    def _build_entry(self, page):
        page_header(
            page, "出入库录入",
            "数据源：华恒玻璃厂poy库存报表.xlsx  ·  12月21日  ·  仅本地读表，不操作 POC",
            actions=[
                ("比对 POC 已录", "secondary.Outline", lambda: self.toast("已比对 POC 已录明细（静态演示）")),
                ("开始录入", "primary", lambda: self.toast("开始录入为静态演示按钮", "success")),
            ],
            menu_builder=lambda p: self.make_more_menu(p),
        )

        # ① 单据方向
        c1 = Card(page, padx=16, pady=12)
        c1.pack(fill="x", pady=(0, 12))
        head = tk.Frame(c1.inner, bg=CARD)
        head.pack(fill="x")
        tk.Label(head, text="单据方向", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
        tk.Label(head, text="切换方向只重新读取本地 Excel 清单，不连接 / 不导航 / 不查询 POC",
                 bg=CARD, fg=SUBTLE, font=F(8)).pack(side="left", padx=(10, 0), pady=3)
        seg = Segmented(
            c1.inner,
            ["采购+调拨入库（合并·默认）", "全部出入库", "领用出库", "采购入库", "调拨入库(转入)"],
            selected=0,
            on_change=lambda i: self.toast("已切换方向（仅界面演示，不读取数据）"),
        )
        seg.pack(anchor="w", pady=(9, 0))

        # ② 汇总指标
        metric_cards(page, [
            ("条数", "3", "条", "入库清单 · 12月21日", PRIMARY),
            ("总件数", "114.00", "件", "含采购入库 + 调拨转入", PRIMARY),
            ("总重量", "84,816.0", "kg", "按报表重量合计", SUCCESS),
            ("差异数", "0", "条", "与 POC 已录核对一致", SUCCESS),
        ])

        # ③ 明细表格
        c3 = Card(page, padx=16, pady=12)
        c3.pack(fill="x", pady=(0, 12))
        h3 = tk.Frame(c3.inner, bg=CARD)
        h3.pack(fill="x", pady=(0, 8))
        tk.Label(h3, text="出入库明细", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
        tk.Label(h3, text="入库（采购 / 转入） · 3 条", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(10, 0), pady=3)
        Pill(h3, "3 条记录", fg="#475569", bg="#F1F5F9", parent_bg=CARD).pack(side="right")
        e = make_entry(h3, "", width=18)
        e.pack(side="right", padx=(0, 8), ipady=3)
        tk.Label(e, text="搜索批号 / 品牌…", bg=INPUT_BG, fg=SUBTLE, font=F(9)).place(x=8, rely=0.5, anchor="w")
        RichTable(
            c3.inner,
            [
                {"key": "row", "title": "行", "min": 44, "anchor": "center"},
                {"key": "brand", "title": "品牌", "min": 86},
                {"key": "spec", "title": "规格", "min": 100},
                {"key": "grade", "title": "等级", "min": 54, "anchor": "center"},
                {"key": "batch", "title": "批号", "min": 170, "kind": "mono"},
                {"key": "pieces", "title": "件数", "min": 64, "kind": "num"},
                {"key": "weight", "title": "重量 (kg)", "min": 96, "kind": "num"},
                {"key": "state", "title": "状态", "min": 78, "anchor": "center", "kind": "pill"},
                {"key": "remark", "title": "备注", "min": 96},
                {"key": "owner", "title": "归属", "min": 240, "weight": 1},
            ],
            [
                ["22", "安徽佑顺", "298dt/288f", "AA", "YS1-1092982881S", "45", "33,480.00",
                 ("已录", SUCCESS, SUCCESS_SOFT), "半消光", "安徽佑顺新材料有限公司"],
                ["69", "新凤鸣", "278dt/288f", "AA", "LP5035-J", "24", "17,856.00",
                 ("待核对", WARNING, WARNING_SOFT), "半消光", "新凤鸣（待核实）"],
                ["83", "安徽佑顺", "278dt/288f", "AA", "YS1-1092782881S", "45", "33,480.00",
                 ("新增", PRIMARY, PRIMARY_SOFT), "半消光", "安徽佑顺新材料有限公司"],
            ],
            row_h=38,
        ).pack(fill="x")

        # ④ POC 合计核对
        c4 = Card(page, padx=16, pady=12)
        c4.pack(fill="x", pady=(0, 12))
        h4 = tk.Frame(c4.inner, bg=CARD)
        h4.pack(fill="x", pady=(0, 8))
        tk.Label(h4, text="POC 合计核对", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
        tk.Label(h4, text="件数 / 重量 · 按单据类别核对", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(10, 0), pady=3)
        Pill(h4, "一致 3 项", fg=SUCCESS, bg=SUCCESS_SOFT, parent_bg=CARD).pack(side="right")
        Pill(h4, "差异 1 项", fg=DANGER, bg=DANGER_SOFT, parent_bg=CARD).pack(side="right", padx=(0, 6))

        def diff_cell(v):
            return v

        RichTable(
            c4.inner,
            [
                {"key": "cat", "title": "类别", "min": 120, "weight": 2},
                {"key": "rp", "title": "报表件数", "min": 80, "kind": "num", "weight": 1},
                {"key": "pp", "title": "POC件数", "min": 80, "kind": "num", "weight": 1},
                {"key": "dp", "title": "件差", "min": 66, "kind": "num", "weight": 1},
                {"key": "rw", "title": "报表重量", "min": 86, "kind": "num", "weight": 1},
                {"key": "pw", "title": "POC重量", "min": 86, "kind": "num", "weight": 1},
                {"key": "dw", "title": "重差", "min": 66, "kind": "num", "weight": 1},
                {"key": "ok", "title": "核对", "min": 84, "anchor": "center", "kind": "pill", "weight": 1},
            ],
            [
                ["采购入库", "114.00", "114.00", "0", "84,816.0", "84,816.0", "0",
                 ("一致", SUCCESS, SUCCESS_SOFT)],
                ["调拨入库", "0.00", "0.00", "0", "0.0", "0.0", "0",
                 ("一致", SUCCESS, SUCCESS_SOFT)],
                ["总入库", "114.00", "114.00", "0", "84,816.0", "84,816.0", "0",
                 ("一致", SUCCESS, SUCCESS_SOFT)],
                ["领用出库", "44.00", "40.00", "+4.00", "0.0", "0.0", "0",
                 ("待核对", DANGER, DANGER_SOFT)],
            ],
            row_h=30, header_h=30,
        ).pack(fill="x")

        # 录入选项（默认折叠）
        c5 = Card(page, padx=14, pady=8)
        c5.pack(fill="x")
        self.opt_card = c5
        strip = tk.Frame(c5.inner, bg=CARD, cursor="hand2")
        strip.pack(fill="x")
        self.opt_chev = tk.Label(strip, text="▸", bg=CARD, fg=PRIMARY, font=F(11, "bold"))
        self.opt_chev.pack(side="left", padx=(0, 6))
        tk.Label(strip, text="录入选项", bg=CARD, fg=TEXT, font=F(10, "bold")).pack(side="left")
        tk.Label(strip, text="  POC 选项 · 录入选项（默认折叠，点击展开）",
                 bg=CARD, fg=SUBTLE, font=F(8)).pack(side="left", pady=3)
        tk.Label(strip, text="保存草稿（待审核） · 审核（高风险） · 连接 POC 录入",
                 bg=CARD, fg=MUTED, font=F(8)).pack(side="right")
        for w in (strip, self.opt_chev) + tuple(strip.winfo_children()):
            w.bind("<Button-1>", self._toggle_options)
        self.opt_body = None
        self.opt_open = False
        self.danger_var = tk.BooleanVar(value=False)

    def _toggle_options(self, _e=None):
        if not self.opt_open:
            if self.opt_body is None:
                self.opt_body = self._build_options_body(self.opt_card.inner)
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

    def _build_options_body(self, parent):
        body = tk.Frame(parent, bg=CARD)
        tk.Frame(body, bg=BORDER_SOFT, height=1).pack(fill="x", pady=(0, 8))

        def row(title, items):
            r = tk.Frame(body, bg=CARD)
            r.pack(fill="x", pady=(0, 6))
            tk.Label(r, text=title, bg=CARD, fg=MUTED, font=F(9, "bold"), width=10, anchor="w").pack(side="left")
            for txt, default, fg in items:
                v = tk.BooleanVar(value=default)
                if txt == "审核（高风险）":
                    def cmd(var=v):
                        if var.get():
                            ok = messagebox.askyesno(
                                "高风险操作确认",
                                "开启『审核（高风险）』后，录入成功会自动尝试审核单据。\n是否确认开启？",
                                parent=self.root)
                            if not ok:
                                var.set(False)
                                return
                            self.toast("已开启审核（高风险），请谨慎使用", "warn")
                    cb = tk.Checkbutton(r, text=txt, variable=v, command=cmd, bg=CARD,
                                        fg=fg or TEXT, activebackground=CARD,
                                        activeforeground=fg or TEXT, selectcolor="#FFFFFF",
                                        font=F(10), bd=0, highlightthickness=0, cursor="hand2")
                else:
                    cb = tk.Checkbutton(r, text=txt, variable=v, bg=CARD, fg=fg or TEXT,
                                        activebackground=CARD, activeforeground=fg or TEXT,
                                        selectcolor="#FFFFFF", font=F(10), bd=0,
                                        highlightthickness=0, cursor="hand2")
                cb.pack(side="left", padx=(0, 16))
            return r

        row("POC 选项", [
            ("启动后自动连接 POC", False, None),
            ("切换方向时自动打开 POC 列表", False, None),
            ("读取前自动同步 POC 日期", True, None),
            ("自动比对 POC", False, None),
        ])
        row("录入选项", [
            ("连接 POC 录入", True, None),
            ("保存草稿（待审核）", True, None),
            ("审核（高风险）", False, WARNING),
            ("比对已有单（不新建）", True, None),
        ])
        return body

    # ---------------- 2. 结存对账 ----------------
    def _build_balance(self, page):
        page_header(page, "结存对账", "库存报表结存 vs POC 库存 · 差异定位与逐批核对",
                    actions=[("导出核对结果", "secondary.Outline",
                              lambda: self.toast("已导出核对结果（静态演示）", "success")),
                             ("开始核对", "primary", lambda: self.toast("开始核对（静态演示）"))])
        self._filter_card(page, [
            ("仓库", "全部仓库", 12, True),
            ("对比日期", "2026-12-21", 12, False),
            ("搜索", "批号 / 品牌 / 规格", 20, False),
        ], extra="共 128 个结存批次")
        metric_cards(page, [
            ("结存批次", "128", "批", "报表结存有效行", PRIMARY),
            ("账实一致", "121", "批", "件数与重量均一致", SUCCESS),
            ("存在差异", "7", "批", "需进一步核对处理", DANGER),
            ("差异重量", "1,284.6", "kg", "POC 比账面偏多", WARNING),
        ])
        c = Card(page, padx=16, pady=12)
        c.pack(fill="x")
        h = tk.Frame(c.inner, bg=CARD)
        h.pack(fill="x", pady=(0, 8))
        tk.Label(h, text="结存核对明细", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
        tk.Label(h, text="按批号 + 等级 + 仓库匹配", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(10, 0), pady=3)
        cbv = tk.BooleanVar(value=False)
        tk.Checkbutton(h, text="只看差异", variable=cbv, bg=CARD, fg=MUTED,
                       activebackground=CARD, selectcolor="#FFFFFF", font=F(9),
                       bd=0, highlightthickness=0).pack(side="right")
        RichTable(c.inner, [
            {"key": "batch", "title": "批号", "min": 150, "kind": "mono"},
            {"key": "brand", "title": "品牌", "min": 84},
            {"key": "spec", "title": "规格", "min": 94},
            {"key": "grade", "title": "等级", "min": 50, "anchor": "center"},
            {"key": "wh", "title": "仓库", "min": 100},
            {"key": "bp", "title": "账面件数", "min": 74, "kind": "num"},
            {"key": "bw", "title": "账面重量", "min": 90, "kind": "num"},
            {"key": "pp", "title": "POC件数", "min": 74, "kind": "num"},
            {"key": "pw", "title": "POC重量", "min": 90, "kind": "num"},
            {"key": "diff", "title": "件差", "min": 54, "kind": "num"},
            {"key": "st", "title": "状态", "min": 78, "anchor": "center", "kind": "pill"},
        ], [
            ["YS1-1092982881S", "安徽佑顺", "298dt/288f", "AA", "原料仓库", "45", "33,480.00", "45", "33,480.00", "0", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["LP5035-J", "新凤鸣", "278dt/288f", "AA", "原料仓库", "24", "17,856.00", "24", "17,856.00", "0", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["YS1-1092782881S", "安徽佑顺", "278dt/288f", "AA", "原料仓库", "45", "33,480.00", "45", "33,480.00", "0", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["NE030703M2", "海宁恒逸", "102dt/72f", "试AA", "原料仓库", "48", "34,560.00", "44", "31,680.00", "+4", ("差异", DANGER, DANGER_SOFT)],
            ["HY3B353", "华亚星海", "83dt/36f", "AA", "原料仓库", "34", "24,480.00", "34", "24,480.00", "0", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["MP3027/F000", "盛虹", "278dt/288f", "AA", "狮子山仓库", "40", "28,800.00", "39", "28,080.00", "+1", ("差异", DANGER, DANGER_SOFT)],
            ["XC050701M", "双兔", "100dt/72f", "B", "狮子山仓库", "8", "3,677.88", "8", "3,680.00", "0", ("待复核", WARNING, WARNING_SOFT)],
            ["BSH208303608S", "恒超", "83dt/36f", "AA", "原料仓库", "42", "30,240.00", "42", "30,240.00", "0", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["I0423/0000", "盛虹", "145dt/72f", "AA", "原料仓库", "34", "24,480.00", "34", "24,480.00", "0", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["X02P01013", "新拓", "85dt/96f", "B", "狮子山仓库", "9", "4,932.62", "9", "4,932.62", "0", ("一致", SUCCESS, SUCCESS_SOFT)],
        ], row_h=40).pack(fill="x")

    # ---------------- 3. 定重校验 ----------------
    def _build_weight(self, page):
        page_header(page, "定重校验", "按 POC 库存定重基准核对报表重量 · 定位偏重 / 偏轻批次",
                    actions=[("导入导出表", "secondary.Outline",
                              lambda: self.toast("已打开导出表选择（静态演示）")),
                             ("开始校验", "primary", lambda: self.toast("开始定重校验（静态演示）"))])
        self._filter_card(page, [
            ("仓库", "全部仓库", 12, True),
            ("偏差阈值", "±0.50%", 10, False),
            ("搜索", "批号 / 品牌", 20, False),
        ], extra="定重基准：POC 库存导出表 · 更新于 09:13")
        metric_cards(page, [
            ("校验批号", "128", "批", "有效定重批次", PRIMARY),
            ("定重一致", "119", "批", "重量偏差在阈值内", SUCCESS),
            ("重量偏差", "9", "批", "超出允许偏差范围", WARNING),
            ("偏差合计", "+386.4", "kg", "偏重 132.0 / 偏轻 -54.0", DANGER),
        ])
        c = Card(page, padx=16, pady=12)
        c.pack(fill="x", pady=(0, 12))
        h = tk.Frame(c.inner, bg=CARD)
        h.pack(fill="x", pady=(0, 8))
        tk.Label(h, text="定重校验明细", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
        tk.Label(h, text="报表重量 vs 定重基准重量", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(10, 0), pady=3)
        tk.Label(h, text="允许偏差 ±0.50%", bg=CARD, fg=SUBTLE, font=F(9)).pack(side="right")
        RichTable(c.inner, [
            {"key": "batch", "title": "批号", "min": 150, "kind": "mono"},
            {"key": "brand", "title": "品牌", "min": 84},
            {"key": "spec", "title": "规格", "min": 94},
            {"key": "grade", "title": "等级", "min": 50, "anchor": "center"},
            {"key": "pcs", "title": "定重件数", "min": 70, "kind": "num"},
            {"key": "std", "title": "定重重量", "min": 90, "kind": "num"},
            {"key": "rep", "title": "报表重量", "min": 90, "kind": "num"},
            {"key": "diff", "title": "重量差", "min": 76, "kind": "num"},
            {"key": "rate", "title": "偏差率", "min": 70, "kind": "num"},
            {"key": "st", "title": "状态", "min": 78, "anchor": "center", "kind": "pill"},
        ], [
            ["YS1-1092982881S", "安徽佑顺", "298dt/288f", "AA", "45", "33,480.00", "33,480.00", "0.0", "0.00%", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["LP5035-J", "新凤鸣", "278dt/288f", "AA", "24", "17,856.00", "17,856.00", "0.0", "0.00%", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["YS1-1092782881S", "安徽佑顺", "278dt/288f", "AA", "45", "33,480.00", "33,480.00", "0.0", "0.00%", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["HY3B353", "华亚星海", "83dt/36f", "AA", "34", "24,480.00", "24,480.00", "0.0", "0.00%", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["BSH208303608S", "恒超", "83dt/36f", "AA", "42", "30,240.00", "30,186.00", "-54.0", "-0.18%", ("偏轻", WARNING, WARNING_SOFT)],
            ["I0423/0000", "盛虹", "145dt/72f", "AA", "34", "24,480.00", "24,612.00", "+132.0", "+0.54%", ("偏重", DANGER, DANGER_SOFT)],
            ["MP3027/F000", "盛虹", "278dt/288f", "AA", "40", "28,800.00", "28,800.00", "0.0", "0.00%", ("一致", SUCCESS, SUCCESS_SOFT)],
            ["XC050701M", "双兔", "100dt/72f", "B", "8", "3,677.88", "3,680.00", "+2.1", "+0.06%", ("待确认", WARNING, WARNING_SOFT)],
        ], row_h=35).pack(fill="x")

        c2 = Card(page, padx=16, pady=10)
        c2.pack(fill="x")
        row = tk.Frame(c2.inner, bg=CARD)
        row.pack(fill="x")
        tk.Label(row, text="校验参数", bg=CARD, fg=TEXT, font=F(10, "bold")).pack(side="left", padx=(0, 18))
        tk.Label(row, text="定重基准：POC 库存导出表", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(0, 18))
        tk.Label(row, text="允许偏差：±0.50%", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(0, 18))
        v = tk.BooleanVar(value=True)
        tk.Label(row, text="忽略 0 件行", bg=CARD, fg=MUTED, font=F(9)).pack(side="right")
        Toggle(row, v).pack(side="right", padx=(0, 8))

    # ---------------- 4. 申请单核对 ----------------
    def _build_request(self, page):
        page_header(page, "申请单核对", "申请单 × 库存报表 · 按批号 / 件数 / 重量逐项匹配",
                    actions=[("导出差异", "secondary.Outline",
                              lambda: self.toast("已导出差异清单（静态演示）", "success")),
                             ("开始核对", "primary", lambda: self.toast("开始申请单核对（静态演示）"))])
        self._filter_card(page, [
            ("申请单文件", "领用申请单_12月21日.xlsx", 26, False),
            ("报表日期", "12月21日", 10, False),
            ("搜索", "申请单号 / 批号", 16, False),
        ], extra="最近读取：11:16:31")
        metric_cards(page, [
            ("申请单", "26", "条", "申请单有效明细行", PRIMARY),
            ("匹配成功", "23", "条", "批号 / 件数 / 重量均匹配", SUCCESS),
            ("差异", "2", "条", "件数不一致需确认", DANGER),
            ("未匹配", "1", "条", "报表中未找到对应批号", WARNING),
        ])
        c = Card(page, padx=16, pady=12)
        c.pack(fill="x")
        h = tk.Frame(c.inner, bg=CARD)
        h.pack(fill="x", pady=(0, 8))
        tk.Label(h, text="申请单匹配明细", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
        tk.Label(h, text="仅列重点申请行 · 共 26 条", bg=CARD, fg=MUTED, font=F(9)).pack(side="left", padx=(10, 0), pady=3)
        Pill(h, "匹配 5 条", fg=SUCCESS, bg=SUCCESS_SOFT, parent_bg=CARD).pack(side="right")
        Pill(h, "差异 / 未匹配 2 条", fg=DANGER, bg=DANGER_SOFT, parent_bg=CARD).pack(side="right", padx=(0, 6))
        RichTable(c.inner, [
            {"key": "no", "title": "申请单号", "min": 140, "kind": "mono"},
            {"key": "who", "title": "申请人", "min": 72},
            {"key": "batch", "title": "批号", "min": 150, "kind": "mono"},
            {"key": "brand", "title": "品牌", "min": 84},
            {"key": "spec", "title": "规格", "min": 94},
            {"key": "req", "title": "申请件数", "min": 72, "kind": "num"},
            {"key": "rep", "title": "报表件数", "min": 72, "kind": "num"},
            {"key": "diff", "title": "件差", "min": 54, "kind": "num"},
            {"key": "st", "title": "状态", "min": 84, "anchor": "center", "kind": "pill"},
            {"key": "note", "title": "备注", "min": 150, "weight": 1},
        ], [
            ["AP-20261221-07", "王芳", "HY3B353", "华亚星海", "83dt/36f", "34", "34", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
            ["AP-20261221-08", "李敏", "LP5035-J", "新凤鸣", "278dt/288f", "24", "24", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
            ["AP-20261221-09", "张伟", "YS1-1092982881S", "安徽佑顺", "298dt/288f", "45", "45", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
            ["AP-20261221-10", "陈杰", "NE030703M2", "海宁恒逸", "102dt/72f", "30", "27", "-3", ("件数差异", DANGER, DANGER_SOFT), "报表少 3 件，待确认"],
            ["AP-20261221-11", "刘洋", "I0423/0000", "盛虹", "145dt/72f", "34", "34", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
            ["AP-20261221-12", "赵磊", "X02P01013", "新拓", "85dt/96f", "9", "9", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
            ["AP-20261221-13", "周婷", "F5501", "春盛", "33dt/24f", "2", "0", "-2", ("未匹配", WARNING, WARNING_SOFT), "报表无此批号"],
            ["AP-20261221-14", "孙浩", "BSH208303608S", "恒超", "83dt/36f", "42", "42", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
            ["AP-20261221-15", "吴静", "MP3027/F000", "盛虹", "278dt/288f", "40", "40", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
            ["AP-20261221-16", "郑凯", "XC050701M", "双兔", "100dt/72f", "8", "8", "0", ("匹配", SUCCESS, SUCCESS_SOFT), "领用出库 · 一致"],
        ], row_h=40).pack(fill="x")

    # ---------------- 5. 一键自动化 ----------------
    def _build_auto(self, page):
        page_header(page, "一键自动化", "按预设流程依次完成读取、比对、录入、回读与执行报告",
                    actions=[("查看历史", "secondary.Outline",
                              lambda: self.toast("已打开执行历史（静态演示）")),
                             ("开始执行", "primary", lambda: self.toast("开始一键自动化（静态演示）", "success"))])
        metric_cards(page, [
            ("今日任务", "3", "个", "2026-12-21 自动执行", PRIMARY),
            ("成功", "2", "个", "已完成并回读确认", SUCCESS),
            ("进行中", "1", "个", "当前任务执行到 2/3", PRIMARY),
            ("失败", "0", "个", "今日无失败任务", SUCCESS),
        ])
        body = tk.Frame(page, bg=BG)
        body.pack(fill="both", expand=True)
        body.grid_columnconfigure(0, weight=3, uniform="auto")
        body.grid_columnconfigure(1, weight=2, uniform="auto")

        left = Card(body, padx=18, pady=14)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        lh = tk.Frame(left.inner, bg=CARD)
        lh.pack(fill="x", pady=(0, 10))
        tk.Label(lh, text="执行流程", bg=CARD, fg=TEXT, font=F(12, "bold")).pack(side="left")
        Pill(lh, "进行中 · 2/3", fg=PRIMARY, bg=PRIMARY_SOFT, parent_bg=CARD).pack(side="right")
        tk.Label(left.inner, text="任务 AUTO-20261221-03  ·  12月21日  ·  采购+调拨入库（合并）",
                 bg=CARD, fg=MUTED, font=F(9)).pack(anchor="w", pady=(0, 12))

        steps = [
            ("检查 POC 连接与业务日期", "已完成 · 2026-12-21", "done"),
            ("读取云端最新库存报表", "已完成 · 3 条 / 114 件", "done"),
            ("比对 POC 已录明细", "已完成 · 差异 0 条", "done"),
            ("开始录入采购入库单", "正在处理 2/3", "running"),
            ("保存并回读确认", "等待中", "wait"),
            ("生成执行报告", "等待中", "wait"),
        ]
        for idx, (title, state, kind) in enumerate(steps, 1):
            row = tk.Frame(left.inner, bg=CARD)
            row.pack(fill="x", pady=4)
            circ = tk.Canvas(row, width=26, height=26, bg=CARD, highlightthickness=0)
            if kind == "done":
                circ.create_oval(2, 2, 24, 24, fill=SUCCESS_SOFT, outline="")
                circ.create_text(13, 13, text="✓", fill=SUCCESS, font=F(10, "bold"))
            elif kind == "running":
                circ.create_oval(2, 2, 24, 24, fill=PRIMARY_SOFT, outline=PRIMARY, width=1)
                circ.create_text(13, 13, text="●", fill=PRIMARY, font=F(9, "bold"))
            else:
                circ.create_oval(2, 2, 24, 24, fill="#F1F5F9", outline="#CBD5E1")
                circ.create_text(13, 13, text=str(idx), fill=SUBTLE, font=F(8, "bold"))
            circ.pack(side="left", padx=(0, 10))
            txt = tk.Frame(row, bg=CARD)
            txt.pack(side="left", fill="x", expand=True)
            tk.Label(txt, text=title, bg=CARD, fg=(TEXT if kind != "wait" else SUBTLE),
                     font=F(10, "bold" if kind == "running" else "normal")).pack(anchor="w")
            if kind == "running":
                tk.Label(row, text=state, bg=CARD, fg=PRIMARY, font=F(9, "bold")).pack(side="right")
            elif kind == "done":
                tk.Label(row, text=state, bg=CARD, fg=MUTED, font=F(9)).pack(side="right")
            else:
                tk.Label(row, text=state, bg=CARD, fg=SUBTLE, font=F(9)).pack(side="right")

        prog = tk.Frame(left.inner, bg="#F8FAFC", highlightthickness=1, highlightbackground=BORDER_SOFT)
        prog.pack(fill="x", pady=(16, 0))
        pr = tk.Frame(prog, bg="#F8FAFC")
        pr.pack(fill="x", padx=14, pady=(12, 6))
        tk.Label(pr, text="正在处理 2/3  ·  第 4 步 / 共 6 步", bg="#F8FAFC", fg=TEXT,
                 font=F(10, "bold")).pack(side="left")
        tk.Label(pr, text="58%", bg="#F8FAFC", fg=PRIMARY, font=F(10, "bold")).pack(side="right")
        bar = Progress(prog, value=58, height=10, bg="#F8FAFC", color=PRIMARY)
        bar.pack(fill="x", padx=14, pady=(0, 12))
        tk.Label(prog, text="预计剩余 00:48  ·  当前批次 LP5035-J（24 件 / 17,856.0 kg）",
                 bg="#F8FAFC", fg=MUTED, font=F(9)).pack(anchor="w", padx=14, pady=(0, 12))

        right_col = tk.Frame(body, bg=BG)
        right_col.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        rc1 = Card(right_col, padx=16, pady=14)
        rc1.pack(fill="x", pady=(0, 12))
        tk.Label(rc1.inner, text="本次任务", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(anchor="w", pady=(0, 10))
        for k, v in [("任务编号", "AUTO-20261221-03"), ("当前方向", "采购+调拨入库（合并）"),
                     ("业务日期", "2026-12-21"), ("操作人", "玻璃厂生产公用"),
                     ("云端版本", "fver 14919"), ("预计耗时", "约 1 分 40 秒")]:
            r = tk.Frame(rc1.inner, bg=CARD)
            r.pack(fill="x", pady=4)
            tk.Label(r, text=k, bg=CARD, fg=MUTED, font=F(9)).pack(side="left")
            tk.Label(r, text=v, bg=CARD, fg=TEXT, font=F(10 or 10, "bold")).pack(side="right")

        rc2 = Card(right_col, padx=16, pady=14)
        rc2.pack(fill="both", expand=True)
        tk.Label(rc2.inner, text="最近执行", bg=CARD, fg=TEXT, font=F(11, "bold")).pack(anchor="w", pady=(0, 8))
        for title, meta, fg, bg in [
            ("采购入库 · 3 条录入成功", "今天 11:17  ·  耗时 1 分 22 秒", SUCCESS, SUCCESS_SOFT),
            ("领用出库 · 第 8 条中断（已续跑）", "今天 10:52  ·  已保存断点", WARNING, WARNING_SOFT),
            ("领用出库 · 35 条全部完成", "昨天 09:51  ·  耗时 4 分 05 秒", SUCCESS, SUCCESS_SOFT),
        ]:
            row = tk.Frame(rc2.inner, bg=CARD)
            row.pack(fill="x", pady=6)
            dot = tk.Canvas(row, width=8, height=8, bg=CARD, highlightthickness=0)
            dot.create_oval(1, 1, 7, 7, fill=fg, outline="")
            dot.pack(side="left", padx=(0, 8), pady=6)
            tf = tk.Frame(row, bg=CARD)
            tf.pack(side="left", fill="x", expand=True)
            tk.Label(tf, text=title, bg=CARD, fg=TEXT, font=F(9, "bold")).pack(anchor="w")
            tk.Label(tf, text=meta, bg=CARD, fg=SUBTLE, font=F(8)).pack(anchor="w")
            Pill(row, "成功" if fg == SUCCESS else "中断", fg=fg, bg=bg, parent_bg=CARD, size=8).pack(side="right")

    # ---------------- 6. 设置 ----------------
    def _build_settings(self, page):
        page_header(page, "设置", "参数仅保存在本机 · 保存后下次启动沿用",
                    actions=[("恢复默认", "secondary.Outline",
                              lambda: self.toast("已恢复默认设置（静态演示）", "warn")),
                             ("保存设置", "primary",
                              lambda: self.toast("设置已保存（静态演示）", "success"))])
        grid = tk.Frame(page, bg=BG)
        grid.pack(fill="both", expand=True)
        grid.grid_columnconfigure(0, weight=1, uniform="set")
        grid.grid_columnconfigure(1, weight=1, uniform="set")
        grid.grid_rowconfigure(0, weight=0)
        grid.grid_rowconfigure(1, weight=0)
        grid.grid_rowconfigure(2, weight=0)

        # 默认表头
        c1 = Card(grid, padx=16, pady=12)
        c1.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=(0, 12))
        self._set_card_title(c1, "默认表头", "新开单据自动带入的表头字段")
        c1.inner.grid_columnconfigure(0, weight=1)
        c1.inner.grid_columnconfigure(1, weight=1)
        body1 = tk.Frame(c1.inner, bg=CARD)
        body1.pack(fill="x")
        body1.grid_columnconfigure(0, weight=1)
        body1.grid_columnconfigure(1, weight=1)
        field_block(body1, "操作人", "玻璃厂生产公用", col=0, row=0)
        field_block(body1, "领用人", "华恒生产部", col=1, row=0, padx=(0, 0))
        field_block(body1, "默认仓库", "华恒原料仓库", col=0, row=1)
        field_block(body1, "默认货位", "原料库-01", col=1, row=1, padx=(0, 0))

        # 拆单安全
        c2 = Card(grid, padx=16, pady=12)
        c2.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=(0, 12))
        self._set_card_title(c2, "拆单安全", "控制单张单据行数与开单前查重")
        body2 = tk.Frame(c2.inner, bg=CARD)
        body2.pack(fill="x")
        body2.grid_columnconfigure(0, weight=1)
        body2.grid_columnconfigure(1, weight=1)
        field_block(body2, "单张行数上限", "100", unit="条", col=0, row=0, spin=True, spin_range=(1, 500))
        field_block(body2, "超出处理", "自动拆单", col=1, row=0, padx=(0, 0))
        toggles = tk.Frame(c2.inner, bg=CARD)
        toggles.pack(fill="x", pady=(2, 0))
        for txt, on in [("开单前查重（同批号同方向跳过）", True), ("保存后回读确认", True)]:
            r = tk.Frame(toggles, bg=CARD)
            r.pack(fill="x", pady=4)
            tk.Label(r, text=txt, bg=CARD, fg=TEXT, font=F(9)).pack(side="left")
            Toggle(r, tk.BooleanVar(value=on)).pack(side="right")

        # 自适应调速
        c3 = Card(grid, padx=16, pady=12)
        c3.grid(row=1, column=0, sticky="nsew", padx=(0, 6), pady=(0, 12))
        self._set_card_title(c3, "自适应调速", "按成功率自动加档 / 失败自动放慢")
        body3 = tk.Frame(c3.inner, bg=CARD)
        body3.pack(fill="x")
        body3.grid_columnconfigure(0, weight=1)
        body3.grid_columnconfigure(1, weight=1)
        field_block(body3, "最小间隔", "0.30", unit="s", col=0, row=0, spin=True)
        field_block(body3, "最大间隔", "3.00", unit="s", col=1, row=0, spin=True, padx=(0, 0))
        field_block(body3, "调速步长", "0.05", unit="s", col=0, row=1, spin=True)
        field_block(body3, "失败加档", "0.20", unit="s", col=1, row=1, spin=True, padx=(0, 0))
        field_block(body3, "成功率目标", "95", unit="%", col=0, row=2, spin=True)
        field_block(body3, "最大连续失败", "3", unit="次", col=1, row=2, spin=True, padx=(0, 0))

        # 看门狗
        c4 = Card(grid, padx=16, pady=12)
        c4.grid(row=1, column=1, sticky="nsew", padx=(6, 0), pady=(0, 12))
        self._set_card_title(c4, "看门狗", "分级探测 POC 忙碌 / 弹窗 / 真卡死")
        body4 = tk.Frame(c4.inner, bg=CARD)
        body4.pack(fill="x")
        body4.grid_columnconfigure(0, weight=1)
        body4.grid_columnconfigure(1, weight=1)
        field_block(body4, "消息超时", "5000", unit="ms", col=0, row=0, spin=True, spin_range=(1000, 60000))
        field_block(body4, "忙碌等待上限", "45", unit="s", col=1, row=0, spin=True, padx=(0, 0))
        field_block(body4, "探测间隔", "2.0", unit="s", col=0, row=1, spin=True)
        field_block(body4, "连续探测次数", "3", unit="次", col=1, row=1, spin=True, padx=(0, 0))
        field_block(body4, "恢复重试次数", "2", unit="次", col=0, row=2, spin=True)
        r = tk.Frame(body4, bg=CARD)
        r.grid(row=2, column=1, sticky="ew", pady=(2, 0))
        tk.Label(r, text="自动处理模态弹窗", bg=CARD, fg=MUTED, font=F(9)).pack(side="left")
        Toggle(r, tk.BooleanVar(value=True)).pack(side="right")

        # 日志缓存（跨两列）
        c5 = Card(grid, padx=16, pady=12)
        c5.grid(row=2, column=0, columnspan=2, sticky="nsew")
        self._set_card_title(c5, "日志缓存", "日志 / 截图保留周期与缓存容量上限")
        body5 = tk.Frame(c5.inner, bg=CARD)
        body5.pack(fill="x")
        for i in range(5):
            body5.grid_columnconfigure(i, weight=1)
        for i, (lab, val, unit) in enumerate([
            ("日志保留", "30", "天"), ("成功截图保留", "7", "天"),
            ("失败截图保留", "30", "天"), ("保留最近执行", "5", "次"), ("缓存上限", "600", "MB"),
        ]):
            field_block(body5, lab, val, unit=unit, col=i, row=0, spin=True,
                        padx=(0, 12) if i < 4 else (0, 0))
        toggles5 = tk.Frame(c5.inner, bg=CARD)
        toggles5.pack(fill="x", pady=(2, 0))
        for txt, on in [("自动清理过期文件", True), ("删除前自动归档", True)]:
            r = tk.Frame(toggles5, bg=CARD)
            r.pack(side="left", padx=(0, 32))
            tk.Label(r, text=txt, bg=CARD, fg=TEXT, font=F(9)).pack(side="left", padx=(0, 8))
            Toggle(r, tk.BooleanVar(value=on)).pack(side="left")

    def _set_card_title(self, card, title, desc):
        head = tk.Frame(card.inner, bg=CARD)
        head.pack(fill="x", pady=(0, 10))
        tk.Label(head, text=title, bg=CARD, fg=TEXT, font=F(11, "bold")).pack(side="left")
        tk.Label(head, text=desc, bg=CARD, fg=SUBTLE, font=F(8)).pack(side="left", padx=(8, 0), pady=3)

    def _filter_card(self, page, fields, extra=""):
        c = Card(page, padx=16, pady=10)
        c.pack(fill="x", pady=(0, 12))
        row = tk.Frame(c.inner, bg=CARD)
        row.pack(fill="x")
        for label, val, width, combo in fields:
            f = inline_field(row, label, val, width=width)
            f.pack(side="left", padx=(0, 16))
        if extra:
            tk.Label(row, text=extra, bg=CARD, fg=SUBTLE, font=F(8)).pack(side="right", pady=4)


def main():
    shots_dir = None
    if "--shots" in sys.argv:
        i = sys.argv.index("--shots")
        shots_dir = sys.argv[i + 1] if i + 1 < len(sys.argv) else "ui_preview"
        shots_dir = os.path.abspath(shots_dir)
        os.makedirs(shots_dir, exist_ok=True)

    root = tb.Window(themename="bootstrap-light", title="POC 出入库助手",
                     size=(1500, 960), position=(80, 40))
    root.report_callback_exception = lambda *a: None
    app = App(root)
    root.update_idletasks()
    root.update()

    if shots_dir:
        order = [
            ("entry", "01_出入库录入.png"),
            ("balance", "02_结存对账.png"),
            ("weight", "03_定重校验.png"),
            ("request", "04_申请单核对.png"),
            ("auto", "05_一键自动化.png"),
            ("settings", "06_设置.png"),
        ]
        root.attributes("-topmost", True)
        root.lift()
        for key, fn in order:
            app.show_page(key)
            root.update_idletasks()
            root.update()
            time.sleep(0.35)
            root.update()
            time.sleep(0.08)
            root.update()
            x, y = root.winfo_rootx(), root.winfo_rooty()
            w, h = root.winfo_width(), root.winfo_height()
            path = os.path.join(shots_dir, fn)
            ImageGrab.grab(bbox=(x, y, x + w, y + h)).save(path)
            print("SHOT", path, w, h)
        root.destroy()
        return
    root.mainloop()


if __name__ == "__main__":
    main()