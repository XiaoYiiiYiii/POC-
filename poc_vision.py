# -*- coding: utf-8 -*-
"""截图识别界面元素（按钮/菜单/标签）并按识别结果决定点击坐标。

定位策略（2026-12-21 新增）：
- 先截取目标窗口/区域（PIL.ImageGrab），对截图做 OCR（RapidOCR，进程内复用引擎）；
- 按目标文字/别名做归一化匹配（精确 > 包含 > 字符相似），多命中时选离参照锚点最近的一个；
- 控件位置变了也能重新在截图里找到；识别不到时调用方才回退原锚点（并计入失败统计、加大间隔）。
- 本模块只负责“找界面元素/按钮”，绝不参与数值录入、查重、合计校验与逐行回读比对；
  那些步骤仍走原有 UIA AutomationId / 网格矩形 / 固定业务逻辑。

注意 DPI：POC 实测环境 1920×1080 / DPI100，截图坐标与屏幕坐标一致；如换分辨率以实际截图坐标为准。
"""
from __future__ import annotations

import os
import re
import time

from poc_docgrid import ocr_image

_PUNCT_RE = re.compile(r"[\s:：,，.。;；、!！?？\"'“”‘’()（）\[\]【】<>《》_\-—+/\\|*#]+")


def norm_text(s) -> str:
    return _PUNCT_RE.sub("", str(s or "")).upper()


def resolve_region(region=None, hwnd=None):
    """把 (l,t,r,b) 或窗口句柄转成屏幕矩形；返回 (l,t,r,b) 或 None(全屏)。"""
    if region:
        try:
            l, t, r, b = [int(v) for v in region]
            if r > l and b > t:
                return (l, t, r, b)
        except Exception:
            pass
    if hwnd:
        try:
            import win32gui
            if win32gui.IsWindow(int(hwnd)) and not win32gui.IsIconic(int(hwnd)):
                l, t, r, b = win32gui.GetWindowRect(int(hwnd))
                if r > l + 20 and b > t + 20:
                    # 稍微裁掉窗口阴影边框
                    return (max(0, l), max(0, t), int(r), int(b))
        except Exception:
            pass
    return None


def grab_screen(region=None):
    """截屏，返回 (PIL.Image, (ox, oy))；OX/OY 为该图左上角对应的屏幕坐标。"""
    from PIL import ImageGrab
    if region:
        l, t, r, b = region
        im = ImageGrab.grab(bbox=(l, t, r, b))
        return im, (l, t)
    im = ImageGrab.grab()
    return im, (0, 0)


def match_score(ocr_text: str, target: str):
    """单目标匹配得分（0 表示不匹配）：精确 100；包含 70~95；字符相似 40~68。"""
    o = norm_text(ocr_text)
    t = norm_text(target)
    if not o or not t:
        return 0.0
    if o == t:
        return 100.0
    if len(t) >= 2 and t in o:
        # 目标越完整得分越高；过长的 OCR 串（整行文字）适当降分
        return 90.0 - min(20.0, max(0, len(o) - len(t)) * 0.8)
    if len(o) >= 2 and o in t:
        return 82.0 - max(0, len(t) - len(o)) * 1.2
    if len(t) >= 2:
        inter = sum(1 for ch in set(t) if ch in set(o))
        cover = inter / max(1, len(set(t)))
        if cover >= 0.66:
            # 顺序一致性加分
            order_ok = 1.0 if any(t[i:i + 2] in o for i in range(max(0, len(t) - 1))) else 0.7
            return 40.0 + 28.0 * cover * order_ok
    return 0.0


def _box_to_rect(box, ox=0, oy=0):
    try:
        xs = [float(p[0]) for p in box]
        ys = [float(p[1]) for p in box]
        return (min(xs) + ox, min(ys) + oy, max(xs) + ox, max(ys) + oy)
    except Exception:
        try:
            l, t, r, b = box
            return (l + ox, t + oy, r + ox, b + oy)
        except Exception:
            return None


def find_text(targets, region=None, hwnd=None, anchor=None, min_score: float = 0.55,
              min_ocr_conf: float = 0.35, max_side: int = 0, prefer: str = ""):
    """截屏识别界面元素：返回最佳命中 dict 或 None。
    targets: 目标文字列表（按优先级，如 ["确认","确定"]）
    region/hwnd: 只看该窗口/区域（hwnd 取窗口矩形）
    anchor: (x,y) 参照锚点；多条同分命中时取离锚点最近的（控件挪位也能跟着找）
    prefer: "top" / "bottom" 多条命中时优先靠上/靠下，再按离锚点距离
    返回 {text, matched, score, x, y, l, t, r, b, conf, dist, all:[...]}
    """
    if isinstance(targets, str):
        targets = [targets]
    targets = [t for t in (targets or []) if str(t or "").strip()]
    if not targets:
        return None
    reg = resolve_region(region, hwnd)
    try:
        im, (ox, oy) = grab_screen(reg)
    except Exception:
        return None
    # 大图按比例缩小可明显提速；坐标再按比例还原
    scale = 1.0
    if max_side and max(im.size) > max_side:
        scale = max_side / float(max(im.size))
        try:
            im = im.resize((max(1, int(im.size[0] * scale)), max(1, int(im.size[1] * scale))))
        except Exception:
            scale = 1.0
    try:
        items = ocr_image(im)
    except Exception:
        return None
    cands = []
    for text, box, conf in items:
        try:
            if conf < min_ocr_conf:
                continue
        except Exception:
            continue
        rect = _box_to_rect(box, 0, 0)
        if rect is None:
            continue
        if scale != 1.0:
            # OCR 在缩小图上识别，先还原缩放坐标，再加区域左上角偏移到屏幕坐标
            rect = (rect[0] / scale, rect[1] / scale, rect[2] / scale, rect[3] / scale)
        rect = (rect[0] + ox, rect[1] + oy, rect[2] + ox, rect[3] + oy)
        best_s, best_t = 0.0, ""
        for tgt in targets:
            sc = match_score(text, tgt)
            # 目标在别名列表里越靠前略微加分，避免短别名抢占精确长目标
            if sc > 0:
                sc -= max(0, targets.index(tgt)) * 0.5
            if sc > best_s:
                best_s, best_t = sc, tgt
        if best_s < min_score:
            continue
        l, t, r, b = rect
        x, y = (l + r) / 2.0, (t + b) / 2.0
        dist = 0.0
        if anchor:
            try:
                dist = ((x - anchor[0]) ** 2 + (y - anchor[1]) ** 2) ** 0.5
            except Exception:
                dist = 0.0
        cands.append({"text": str(text), "matched": best_t, "score": round(best_s, 2),
                      "x": int(round(x)), "y": int(round(y)),
                      "l": l, "t": t, "r": r, "b": b, "conf": round(float(conf), 3),
                      "dist": round(dist, 1)})
    if not cands:
        return None
    # 排序：得分高优先（同分档内再按距离/上下偏好），避免 OCR 长串偶然包含目标抢走精确命中
    cands.sort(key=lambda c: (-c["score"], c["dist"]))

    def _pick_pool():
        top = cands[0]["score"]
        pool = [c for c in cands if c["score"] >= top - 1.5]
        if anchor:
            pool.sort(key=lambda c: c["dist"])
        elif prefer == "top":
            pool.sort(key=lambda c: c["t"])
        elif prefer == "bottom":
            pool.sort(key=lambda c: -c["b"])
        return pool

    pool = _pick_pool()
    best = dict(pool[0])
    best["all"] = [{"text": c["text"], "x": c["x"], "y": c["y"], "score": c["score"]} for c in pool[:8]]
    return best


def exists_text(targets, region=None, hwnd=None, min_score: float = 0.55) -> bool:
    return find_text(targets, region=region, hwnd=hwnd, min_score=min_score) is not None