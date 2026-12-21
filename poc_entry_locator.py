# -*- coding: utf-8 -*-
"""POC 顶部入口视觉自适应定位（三级策略）+ 按下状态/状态栏 OCR/列表区域就绪探测。

三级定位（每级都先把 POC 主窗口激活到前台再操作）：
  ① UIA：按控件名找入口按钮（Name 精确/包含目标入口名）
  ② OCR：对 POC 窗口顶部区域截图做 RapidOCR，识别入口文字坐标点击
  ③ OpenCV 多尺度模板匹配：templates/<入口名>.png（图标+文字标准图），
     相似度 > 0.8 且唯一命中才点击；低于 0.8 或同屏多个高度相似目标 → 禁止点击，
     截图记日志，交人工处理；分辨率/窗口缩放变化时自动按多个缩放比例重试。

就绪判据（POC 列表页没有标题栏，不再依赖窗口标题）：
  1) 顶部对应入口按钮呈按下/选中状态（UIA 选中/按下模式，或截图像素高亮外观变化）
  2) 底部状态栏 OCR 出现 “操作模块:<入口名>”
  3) 中间列表区域加载完成（查询状态结束 + 行数连续稳定）
"""
from __future__ import annotations

import json
import os
import re
import time

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(HERE, "templates")
STATS_PATH = os.path.join(HERE, "_poc_data", "entry_locator_stats.json")

MIN_TEMPLATE_SCORE = 0.80
ICON_WARN_CONSECUTIVE = 3
VIA_LABEL = {"uia": "接口", "ocr": "OCR", "icon": "图标"}

_PUNCT_RE = re.compile(r"[\s:：,，.。;；、!！?？\"'“”‘’()（）\[\]【】<>《》_\-—+/\\|*#]+")


def norm_text(s) -> str:
    return _PUNCT_RE.sub("", str(s or "")).upper()


class EntryLocateError(RuntimeError):
    """三级入口定位全部失败（含低分/多目标防误点拒绝点击）。"""
    def __init__(self, msg, info=None):
        super().__init__(msg)
        self.info = dict(info or {})


# ---------------------------------------------------------------- 模板 / 统计
def template_path(list_name: str) -> str:
    return os.path.join(TEMPLATES_DIR, f"{list_name}.png")


def template_exists(list_name: str) -> bool:
    return os.path.isfile(template_path(list_name))


def _load_stats(path=None) -> dict:
    p = path or STATS_PATH
    try:
        with open(p, "r", encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _save_stats(data: dict, path=None):
    p = path or STATS_PATH
    try:
        os.makedirs(os.path.dirname(p), exist_ok=True)
        tmp = p + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, p)
    except Exception:
        pass


def record_locate_result(list_name: str, via: str, score: float, xy, path=None) -> dict:
    """记录命中方式；返回 {consecutive_icon, suggest_template, warned_now}。
    连续 ICON_WARN_CONSECUTIVE 次仅靠图标模板命中 → suggest_template=True，并提示补模板图。"""
    p = path or STATS_PATH
    data = _load_stats(p)
    rec = dict(data.get(list_name) or {})
    if via == "icon":
        rec["consecutive_icon"] = int(rec.get("consecutive_icon") or 0) + 1
    else:
        rec["consecutive_icon"] = 0
        rec["icon_warned"] = False
    consec = int(rec.get("consecutive_icon") or 0)
    suggest = consec >= ICON_WARN_CONSECUTIVE
    warned_now = False
    if suggest and not rec.get("icon_warned"):
        rec["icon_warned"] = True
        warned_now = True
    rec.update({
        "last_via": via, "last_score": round(float(score or 0.0), 4),
        "last_xy": [int(xy[0]), int(xy[1])] if xy else None,
        "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
    })
    data[list_name] = rec
    _save_stats(data, p)
    return {"consecutive_icon": consec, "suggest_template": suggest, "warned_now": warned_now}


# ---------------------------------------------------------------- 窗口/截图/激活
def _real_hwnd(hwnd) -> bool:
    try:
        import win32gui
        return bool(hwnd) and bool(win32gui.IsWindow(int(hwnd)))
    except Exception:
        return False


def is_foreground(hwnd) -> bool:
    """目标窗口（或其顶层根窗）当前是否在前台；被别的窗口遮挡时截屏会拍到别的程序。"""
    try:
        import win32gui
        h = int(hwnd)
        fg = int(win32gui.GetForegroundWindow() or 0)
        if not fg:
            return False
        if fg == h:
            return True
        try:
            return int(win32gui.GetAncestor(fg, 2)) == h   # GA_ROOT
        except Exception:
            return False
    except Exception:
        return False


def activate_window(hwnd, activate=None):
    """把 POC 主窗口激活到前台；优先用调用方注入的 _force_front（含 AttachThreadInput）。
    真实窗口必须确认已在前台才返回 True（否则截屏/点击会落到遮挡窗口上，必须禁止）；
    测试用的假句柄（非真实窗口）直接返回 True。"""
    h = 0
    try:
        h = int(hwnd)
    except Exception:
        h = 0
    real = _real_hwnd(h)
    if callable(activate):
        try:
            activate(h)
        except Exception:
            pass
    if real and is_foreground(h):
        return True
    # 注入激活失败/未注入：用 win32 直接置前再试
    try:
        import win32gui
        import win32con
        if not h or not _real_hwnd(h):
            return True
        for _ in range(2):
            if win32gui.IsIconic(h):
                win32gui.ShowWindow(h, win32con.SW_RESTORE)
            try:
                win32gui.SetForegroundWindow(h)
            except Exception:
                pass
            try:
                win32gui.BringWindowToTop(h)
            except Exception:
                pass
            time.sleep(0.15)
            if is_foreground(h):
                return True
        try:
            win32gui.ShowWindow(h, win32con.SW_MAXIMIZE)
            time.sleep(0.2)
        except Exception:
            pass
        return is_foreground(h)
    except Exception:
        return not real


def window_screen_rect(hwnd):
    """返回窗口在屏幕上的可见矩形 (l,t,r,b) 与左上角偏移 (l,t)。"""
    try:
        import win32gui
        import win32api
        l, t, r, b = win32gui.GetWindowRect(int(hwnd))
        sw = win32api.GetSystemMetrics(0)
        sh = win32api.GetSystemMetrics(1)
        l, t = max(0, int(l)), max(0, int(t))
        r, b = min(sw, int(r)), min(sh, int(b))
        if r - l < 50 or b - t < 50:
            return None
        return (l, t, r, b)
    except Exception:
        return None


def grab_window(hwnd):
    """截取 POC 窗口可见区域；返回 (PIL.Image, (ox, oy)) 屏幕偏移。"""
    from PIL import ImageGrab
    reg = window_screen_rect(hwnd)
    if reg is None:
        im = ImageGrab.grab()
        return im, (0, 0)
    l, t, r, b = reg
    im = ImageGrab.grab(bbox=(l, t, r, b))
    return im, (l, t)


# ---------------------------------------------------------------- ① UIA 按控件名
def _ctrl_rect(c):
    try:
        r = c.BoundingRectangle
        if r and r.right > r.left and r.bottom > r.top:
            return (int(r.left), int(r.top), int(r.right), int(r.bottom))
    except Exception:
        pass
    return None


def find_by_uia(main_hwnd, list_name: str):
    """① UIA 按控件名找入口按钮（Name 精确优先/包含次之，限窗口上部入口区）。"""
    try:
        import uiautomation as auto
        main = auto.ControlFromHandle(int(main_hwnd))
        if main is None:
            return None
    except Exception:
        return None
    win = window_screen_rect(main_hwnd) or (0, 0, 1920, 1080)
    win_top, win_h = win[1], win[3] - win[1]
    ribbon_bottom = win_top + max(170, int(win_h * 0.28))
    target = norm_text(list_name)
    cands = []

    def walk(c, d=0):
        if d > 9:
            return
        try:
            ct = c.ControlTypeName
            nm = (c.Name or "").strip()
            if ct in ("ButtonControl", "ListItemControl", "MenuItemControl",
                      "SplitButtonControl", "TabItemControl") and nm:
                n = norm_text(nm)
                if target and (n == target or target in n):
                    rct = _ctrl_rect(c)
                    if rct and rct[1] <= ribbon_bottom and rct[3] >= win_top:
                        sc = 1.0 if n == target else 0.90
                        cands.append({"via": "uia", "score": sc, "rect": rct,
                                      "x": (rct[0] + rct[2]) // 2, "y": (rct[1] + rct[3]) // 2,
                                      "ctrl_name": nm, "control": c})
            for ch in c.GetChildren():
                walk(ch, d + 1)
        except Exception:
            pass
    walk(main)
    if not cands:
        return None
    cands.sort(key=lambda h: (-h["score"], h["rect"][1], h["rect"][0]))
    return cands[0]


# ---------------------------------------------------------------- ② OCR 入口文字
def find_by_ocr(hwnd, list_name: str):
    """② 对 POC 窗口顶部入口区截屏 OCR，识别入口文字坐标。"""
    try:
        import poc_vision
        from poc_docgrid import ocr_image
    except Exception:
        return None
    try:
        im, (ox, oy) = grab_window(hwnd)
    except Exception:
        return None
    # 只识别顶部 Ribbon 区域，避免底部状态栏 “操作模块:...” 同名文字误命中；
    # 横向分块 OCR（宽 800 重叠 40）：RapidOCR 对 1920 整行会把相邻入口文字合并/漏识别
    top_h = min(im.height, max(180, int(im.height * 0.19)))
    top = im.crop((0, 0, im.width, top_h))
    cands = []
    tile_w, overlap = 800, 40
    x0 = 0
    tiles = []
    while x0 < top.width:
        x1 = min(top.width, x0 + tile_w)
        tiles.append((x0, x1))
        if x1 >= top.width:
            break
        x0 += tile_w - overlap
    for tx0, tx1 in tiles:
        tile = top.crop((tx0, 0, tx1, top_h))
        scale = 1.0
        try:
            items = ocr_image(tile)
        except Exception:
            continue
        for text, box, conf in items:
            try:
                if float(conf) < 0.30:
                    continue
            except Exception:
                pass
            sc = poc_vision.match_score(text, list_name)
            if sc < 70.0:
                continue
            try:
                xs = [float(p[0]) / scale + tx0 for p in box]
                ys = [float(p[1]) / scale for p in box]
            except Exception:
                try:
                    l, t, r, b = box
                    xs = [l / scale + tx0, r / scale + tx0]
                    ys = [t / scale, b / scale]
                except Exception:
                    continue
            l2, t2, r2, b2 = min(xs) + ox, min(ys) + oy, max(xs) + ox, max(ys) + oy
            cands.append({"via": "ocr", "score": round(sc / 100.0, 3),
                          "x": int(round((l2 + r2) / 2)), "y": int(round((t2 + b2) / 2)),
                          "rect": (int(l2), int(t2), int(r2), int(b2)),
                          "ocr_text": str(text), "conf": float(conf)})
    if not cands:
        return None
    cands.sort(key=lambda h: (-h["score"], h["rect"][1], h["rect"][0]))
    return cands[0]


# ---------------------------------------------------------------- ③ OpenCV 多尺度模板
def _read_cv_unicode(path):
    import cv2
    import numpy as np
    try:
        buf = np.fromfile(path, dtype=np.uint8)
        if buf.size == 0:
            return None
        return cv2.imdecode(buf, cv2.IMREAD_COLOR)
    except Exception:
        return None


def _iou(a, b):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    x1, y1 = max(ax, bx), max(ay, by)
    x2, y2 = min(ax + aw, bx + bw), min(ay + ah, by + bh)
    iw, ih = max(0, x2 - x1), max(0, y2 - y1)
    inter = iw * ih
    if inter <= 0:
        return 0.0
    return inter / float(aw * ah + bw * bh - inter)


def template_scales(win_h: int, base_h: int = 1048):
    scales = [0.50, 0.60, 0.70, 0.80, 0.90, 1.00, 1.10, 1.25, 1.40, 1.60, 1.80, 2.00]
    try:
        ratio = float(win_h) / float(base_h)
        if 0.35 <= ratio <= 3.0:
            for k in (0.9, 1.0, 1.1):
                scales.append(round(ratio * k, 3))
    except Exception:
        pass
    out, seen = [], set()
    for s in sorted(scales):
        r = round(float(s), 3)
        if 0.3 <= r <= 3.0 and r not in seen:
            seen.add(r)
            out.append(r)
    return out


def find_by_template(hwnd, list_name: str, tpl_path: str = None, min_score: float = None,
                     grab=None):
    """③ OpenCV 多尺度模板匹配。返回 dict：
      ok=True 命中唯一且 score>min_score；ok=False 时 reason 说明（低分/多目标/模板缺失），
      低分/多目标都绝不返回可点击坐标。"""
    min_score = float(MIN_TEMPLATE_SCORE if min_score is None else min_score)
    path = tpl_path or template_path(list_name)
    if not os.path.isfile(path):
        return {"ok": False, "via": "icon", "reason": f"模板文件不存在：{path}",
                "missing_template": True, "score": 0.0}
    try:
        import cv2
        import numpy as np
    except Exception as e:
        return {"ok": False, "via": "icon", "reason": f"OpenCV 不可用：{e}", "score": 0.0}
    tpl0 = _read_cv_unicode(path)
    if tpl0 is None:
        return {"ok": False, "via": "icon", "reason": f"模板文件读取失败：{path}", "score": 0.0}
    try:
        if grab is not None:
            im, (ox, oy) = grab(hwnd)
        else:
            im, (ox, oy) = grab_window(hwnd)
        rgb = np.array(im.convert("RGB"))
        # 只在窗口顶部入口区匹配（图标+文字只会出现在 Ribbon 顶部）
        top_h = min(rgb.shape[0], max(230, int(rgb.shape[0] * 0.30)))
        top = rgb[:top_h, :, :]
        bgr = cv2.cvtColor(top, cv2.COLOR_RGB2BGR)
    except Exception as e:
        return {"ok": False, "via": "icon", "reason": f"截屏失败：{type(e).__name__}: {e}", "score": 0.0}
    H, W = bgr.shape[:2]
    full_h = int(im.height)   # 用整窗高度算分辨率/缩放比例（bgr 只是顶部裁剪条）
    h0, w0 = tpl0.shape[:2]
    best = {"score": -1.0}
    cands = []
    for s in template_scales(full_h):
        tw, th = int(round(w0 * s)), int(round(h0 * s))
        if tw < 10 or th < 10 or tw > W or th > H:
            continue
        try:
            tpl = cv2.resize(tpl0, (tw, th), interpolation=cv2.INTER_AREA if s < 1 else cv2.INTER_CUBIC)
            res = cv2.matchTemplate(bgr, tpl, cv2.TM_CCOEFF_NORMED)
            _minv, maxv, _minl, maxl = cv2.minMaxLoc(res)
            if float(maxv) > float(best["score"]):
                best = {"score": float(maxv), "px": int(maxl[0]), "py": int(maxl[1]),
                        "w": tw, "h": th, "scale": s}
            # 收集该尺度下所有 ≥0.80 的独立峰（用连通域分开同一目标的相邻响应）
            mask = (res >= min_score).astype(np.uint8)
            if int(mask.sum()) == 0:
                continue
            n, labels, stats, _cent = cv2.connectedComponentsWithStats(mask, 8)
            for i in range(1, n):
                x0 = int(stats[i, cv2.CC_STAT_LEFT]); y0 = int(stats[i, cv2.CC_STAT_TOP])
                ww = int(stats[i, cv2.CC_STAT_WIDTH]); hh = int(stats[i, cv2.CC_STAT_HEIGHT])
                if ww <= 0 or hh <= 0:
                    continue
                sub = res[y0:y0 + hh, x0:x0 + ww]
                idx = np.unravel_index(int(np.argmax(sub)), sub.shape)
                py, px = y0 + int(idx[0]), x0 + int(idx[1])
                cands.append({"score": float(res[py, px]), "px": int(px), "py": int(py),
                              "w": tw, "h": th, "scale": s})
        except Exception:
            continue
    if best["score"] < 0:
        return {"ok": False, "via": "icon", "reason": "所有缩放比例均无法匹配（模板大于窗口或匹配异常）",
                "score": 0.0, "min_score": min_score}
    if best["score"] < min_score:
        return {"ok": False, "via": "icon",
                "reason": f"模板匹配最高分 {best['score']:.3f} < {min_score:.2f}（缩放={best['scale']}）",
                "score": round(best["score"], 4), "scale": best["scale"], "min_score": min_score}
    # NMS 去重：同一位置在不同缩放比例/相邻尺度的重复命中合并，保留最高分
    cands.sort(key=lambda c: -c["score"])
    kept = []
    for c in cands:
        same = False
        for k in kept:
            if _iou((c["px"], c["py"], c["w"], c["h"]),
                    (k["px"], k["py"], k["w"], k["h"])) > 0.30:
                same = True
                break
            # 中心距离过近也视为同一目标（多尺度尺寸差异导致 IoU 偏低）
            cx1, cy1 = c["px"] + c["w"] / 2.0, c["py"] + c["h"] / 2.0
            cx2, cy2 = k["px"] + k["w"] / 2.0, k["py"] + k["h"] / 2.0
            if abs(cx1 - cx2) < min(c["w"], c["h"]) * 0.35 and abs(cy1 - cy2) < min(c["h"], c["w"]) * 0.35:
                same = True
                break
        if not same:
            kept.append(c)
    if not kept:
        kept = [best]
    top1 = kept[0]
    # 多个高度相似目标：除最佳外，还有 score ≥ 0.80 且与最佳分差 ≤ 0.05 的独立目标 → 禁止点击
    similar = [c for c in kept[1:]
               if c["score"] >= min_score and c["score"] >= top1["score"] - 0.05]
    if similar:
        pos = [f"({int(ox + c['px'] + c['w'] / 2)},{int(oy + c['py'] + c['h'] / 2)} score={c['score']:.3f} scale={c['scale']})"
               for c in [top1] + similar[:2]]
        return {"ok": False, "via": "icon", "ambiguous": True,
                "reason": f"同屏找到多个高度相似目标（{1 + len(similar)} 个），禁止点击：" + " / ".join(pos),
                "score": round(top1["score"], 4), "scale": top1["scale"],
                "candidates": pos, "min_score": min_score}
    sx, sy = int(ox + top1["px"]), int(oy + top1["py"])
    sw, sh = int(top1["w"]), int(top1["h"])
    return {"ok": True, "via": "icon", "score": round(float(top1["score"]), 4),
            "scale": top1["scale"], "x": int(sx + sw // 2), "y": int(sy + sh // 2),
            "rect": (sx, sy, sx + sw, sy + sh), "min_score": min_score,
            "reason": "", "all_scales": True}


# ---------------------------------------------------------------- 三级入口定位并点击
def _default_shot(hwnd, list_name, reason):
    try:
        import log_manager
        return log_manager.capture_failure_shot(batch=list_name, reason=reason, poc_hwnd=hwnd,
                                                prefix="入口定位失败")
    except Exception:
        return ""


def locate_and_click_entry(list_name: str, main_hwnd: int, activate=None, log=None,
                           shot=None, notify=None, stats_path=None) -> dict:
    """三级策略依次尝试定位入口并点击；每级先激活 POC 窗口。
    成功返回 info（含 via/score/x/y/rect），全失败抛 EntryLocateError。"""
    import pyautogui
    log = log or (lambda m: print(m))
    shot = shot or (lambda reason: _default_shot(main_hwnd, list_name, reason))
    hit = None
    reasons = []

    def _click(h):
        x, y = int(round(h["x"])), int(round(h["y"]))
        pyautogui.click(x, y)
        hit_info = dict(h)
        hit_info.update({"ok": True, "list_name": list_name, "x": x, "y": y})
        via = h.get("via") or "uia"
        score = float(h.get("score") or 1.0)
        st = record_locate_result(list_name, via, score, (x, y), path=stats_path)
        log(f"[入口定位] 目标={list_name} 命中方式={VIA_LABEL.get(via, via)} "
            f"相似度={score:.3f} 坐标=({x},{y})"
            + (f" 缩放={h.get('scale')}" if h.get("scale") is not None else "")
            + (f" OCR文字『{h.get('ocr_text', '')}』" if h.get("ocr_text") else ""))
        if st.get("suggest_template"):
            msg = (f"[入口定位提醒] {list_name} 连续 {st['consecutive_icon']} 次仅靠图标模板匹配才命中，"
                   f"该入口建议补一张新模板图（替换 templates/{list_name}.png）")
            log(msg)
            if callable(notify) and st.get("warned_now"):
                try:
                    notify(list_name, st["consecutive_icon"], msg)
                except Exception:
                    pass
        hit_info["consecutive_icon"] = st.get("consecutive_icon", 0)
        return hit_info

    def _activate_or_reason(tag):
        if activate_window(main_hwnd, activate):
            return True
        reasons.append(f"{tag}：POC 未激活到前台（可能被其它窗口遮挡），禁止截屏点击")
        log(f"[入口定位] {tag} POC 窗口未能激活到前台（被遮挡/置前失败），禁止在该级截屏点击")
        return False

    # ---- 第 1 级：UIA 按控件名 ----
    if not _activate_or_reason("第1级"):
        shot_path = ""
        try:
            shot_path = shot("POC未激活到前台") or ""
        except Exception:
            shot_path = ""
        raise EntryLocateError(f"入口『{list_name}』定位中止：POC 未激活到前台（禁止点击）",
                               info={"list_name": list_name, "ok": False, "reasons": reasons,
                                     "shot": shot_path, "foreground": False})
    try:
        hit = find_by_uia(main_hwnd, list_name)
        if hit is not None:
            return _click(hit)
        reasons.append("接口未找到同名按钮")
        log(f"[入口定位] 第1级 接口按控件名未找到『{list_name}』→ 转 OCR")
    except Exception as e:
        reasons.append(f"接口异常：{e}")
        log(f"[入口定位] 第1级 接口异常（{type(e).__name__}: {e}）→ 转 OCR")

    # ---- 第 2 级：OCR 入口文字 ----
    if not _activate_or_reason("第2级"):
        hit = None
    else:
        try:
            hit = find_by_ocr(main_hwnd, list_name)
            if hit is not None:
                return _click(hit)
            reasons.append("OCR 未识别到入口文字")
            log(f"[入口定位] 第2级 OCR 未识别到『{list_name}』→ 转图标模板匹配")
        except Exception as e:
            reasons.append(f"OCR异常：{e}")
            log(f"[入口定位] 第2级 OCR 异常（{type(e).__name__}: {e}）→ 转图标模板匹配")

    # ---- 第 3 级：OpenCV 多尺度模板匹配（图标+文字） ----
    if not _activate_or_reason("第3级"):
        res = {"ok": False, "via": "icon", "reason": "POC 未激活到前台，禁止模板匹配后点击", "score": 0.0}
    else:
        try:
            res = find_by_template(main_hwnd, list_name)
        except Exception as e:
            res = {"ok": False, "via": "icon", "reason": f"模板匹配异常：{type(e).__name__}: {e}", "score": 0.0}
    if res.get("ok"):
        return _click(res)
    # 防误点：低分/多目标/模板缺失都禁止点击，截图记日志转人工
    reason = res.get("reason") or "图标模板匹配失败"
    reasons.append(reason)
    shot_path = ""
    try:
        shot_path = shot(reason) or ""
    except Exception:
        shot_path = ""
    log(f"[入口定位] 第3级 图标模板匹配未通过，已禁止点击：{reason}"
        + (f"；失败截图={shot_path}" if shot_path else "；失败截图保存失败"))
    raise EntryLocateError(
        f"入口『{list_name}』三级定位均失败：{'；'.join(reasons)}",
        info={"list_name": list_name, "ok": False, "reasons": reasons,
              "template": template_path(list_name), "template_exists": template_exists(list_name),
              "score": res.get("score"), "scale": res.get("scale"),
              "ambiguous": bool(res.get("ambiguous")), "shot": shot_path})


# ---------------------------------------------------------------- 按下/选中状态
def _scan_uia_button(main_hwnd, list_name, rect):
    """在 UIA 树中找与入口按钮矩形重叠的控件，读取 Selection/Toggle/Legacy 状态。"""
    try:
        import uiautomation as auto
        main = auto.ControlFromHandle(int(main_hwnd))
        if main is None:
            return None
    except Exception:
        return None
    target = norm_text(list_name)
    hit = []

    def check(c):
        st = {}
        pressed = False
        try:
            nm = (c.Name or "").strip()
        except Exception:
            nm = ""
        try:
            sp = c.GetSelectionItemPattern()
            if sp is not None and bool(sp.IsSelected):
                pressed = True
                st["selected"] = True
        except Exception:
            pass
        try:
            tp = c.GetTogglePattern()
            if tp is not None and int(tp.ToggleState) != 0:
                pressed = True
                st["toggle"] = int(tp.ToggleState)
        except Exception:
            pass
        try:
            lp = c.GetLegacyIAccessiblePattern()
            if lp is not None:
                state = int(lp.State)
                # STATE_SYSTEM_SELECTED=0x2, PRESSED=0x4, CHECKED=0x10
                checks = (state & 0x2) or (state & 0x4) or (state & 0x10)
                st["legacy_state"] = state
                if checks:
                    pressed = True
        except Exception:
            pass
        if pressed:
            hit.append({"ctrl_name": nm, **st})
        return nm

    def walk(c, d=0):
        if d > 10 or hit:
            return
        try:
            ct = c.ControlTypeName
            rct = _ctrl_rect(c)
            if rct and ct in ("ButtonControl", "ListItemControl", "MenuItemControl",
                              "SplitButtonControl", "TabItemControl", "PaneControl"):
                nm = (c.Name or "").strip()
                overlaps = rect is not None and not (rct[2] < rect[0] or rct[0] > rect[2]
                                                     or rct[3] < rect[1] or rct[1] > rect[3])
                name_match = bool(target and nm and (norm_text(nm) == target or target in norm_text(nm)))
                if overlaps or name_match:
                    check(c)
                    if hit:
                        return
            for ch in c.GetChildren():
                walk(ch, d + 1)
        except Exception:
            pass
    walk(main)
    return hit[0] if hit else None


def entry_pressed_state(list_name: str, main_hwnd: int, entry_rect=None, activate=None,
                        grab=None, log=None) -> dict:
    """检查顶部对应入口按钮是否呈按下/选中状态。
    判定：UIA Selected/Toggled/Pressed 状态；或截图像素显示按钮出现按下/选中高亮
    （蓝色高亮边框/底色明显高于正常模板，或与正常模板外观差异明显）。"""
    log = log or (lambda m: None)
    if _real_hwnd(main_hwnd) and not activate_window(main_hwnd, activate):
        return {"pressed": False, "via": "foreground", "score": 0.0,
                "detail": "POC 未激活到前台（被其它窗口遮挡），跳过外观判定"}
    rect = tuple(entry_rect) if entry_rect else None
    if rect is None:
        # 无缓存矩形时，只定位不点击（OCR 入口文字最稳，其次 UIA）
        try:
            h = find_by_ocr(main_hwnd, list_name) or find_by_uia(main_hwnd, list_name)
            if h:
                rect = tuple(h.get("rect"))
        except Exception:
            rect = None
    if rect is None:
        return {"pressed": False, "via": "none", "score": 0.0, "detail": "未找到入口按钮位置"}
    # 1) UIA 选中/按下模式
    try:
        u = _scan_uia_button(main_hwnd, list_name, rect)
        if u:
            return {"pressed": True, "via": "uia", "score": 1.0, "detail": u}
    except Exception:
        pass
    # 2) 截图外观：蓝色高亮/与正常模板差异
    try:
        import numpy as np
        im, (ox, oy) = (grab(main_hwnd) if grab is not None else grab_window(main_hwnd))
        l, t, r, b = [int(v) for v in rect]
        # 与窗口截图坐标对齐：rect 是屏幕坐标，转换到截图内坐标
        x1, y1 = max(0, l - int(ox)), max(0, t - int(oy))
        x2, y2 = min(im.width, r - int(ox)), min(im.height, b - int(oy))
        if x2 - x1 < 6 or y2 - y1 < 6:
            return {"pressed": False, "via": "visual", "score": 0.0, "detail": "入口矩形超出截图"}
        patch = np.asarray(im.convert("RGB").crop((x1, y1, x2, y2))).astype(int)
        R, G, B = patch[..., 0], patch[..., 1], patch[..., 2]
        lum = patch.mean(axis=2)
        blueborder = float(((B > R + 30) & (B > G + 5)).mean())
        tint = float(((B > R + 8) & (B >= G) & (lum > 140)).mean())
        # 正常模板同指标基线（按下时高亮边框/底色应明显增加）
        tpl_path = template_path(list_name)
        b_base, t_base, diff = 0.0, 0.0, 0.0
        if os.path.isfile(tpl_path):
            try:
                from PIL import Image
                tpl_im = Image.open(tpl_path).convert("RGB").resize((max(1, x2 - x1), max(1, y2 - y1)))
                tp = np.asarray(tpl_im).astype(int)
                tR, tG, tB = tp[..., 0], tp[..., 1], tp[..., 2]
                tlum = tp.mean(axis=2)
                b_base = float(((tB > tR + 30) & (tB > tG + 5)).mean())
                t_base = float(((tB > tR + 8) & (tB >= tG) & (tlum > 140)).mean())
                diff = float(np.abs(patch - tp).mean()) / 255.0
            except Exception:
                pass
        # 阈值：正常普通入口 blueborder≈0.02-0.05 / tint≈0.04-0.10；选中/按下高亮时 border≈0.13+（实测）
        # 同时保留与正常模板的外观差异 diff（灰色按下/背景改变也能检出）
        high_blue = (blueborder >= 0.085) or (tint >= 0.115)
        visual_pressed = high_blue or diff >= 0.075
        score = max(blueborder, tint, diff)
        detail = (f"blueborder={blueborder:.3f}(模板{b_base:.3f}) tint={tint:.3f}(模板{t_base:.3f}) "
                  f"diff={diff:.3f}")
        return {"pressed": bool(visual_pressed), "via": "visual",
                "score": round(float(score), 3), "detail": detail}
    except Exception as e:
        return {"pressed": False, "via": "visual", "score": 0.0,
                "detail": f"外观检测异常：{type(e).__name__}: {e}"}


# ---------------------------------------------------------------- 底部状态栏 OCR
def read_status_bar(list_name: str, main_hwnd: int, activate=None, grab=None) -> dict:
    """OCR POC 窗口底部状态栏，确认出现 “操作模块:<入口名>” 字样。"""
    try:
        from poc_docgrid import ocr_image
    except Exception as e:
        return {"ok": False, "text": "", "reason": f"OCR 模块不可用：{e}"}
    try:
        if _real_hwnd(main_hwnd):
            if not activate_window(main_hwnd, activate):
                return {"ok": False, "text": "",
                        "reason": "POC 未激活到前台（被其它窗口遮挡），状态栏 OCR 已跳过"}
        elif activate is not None:
            activate_window(main_hwnd, activate)
        im, (ox, oy) = (grab(main_hwnd) if grab is not None else grab_window(main_hwnd))
    except Exception as e:
        return {"ok": False, "text": "", "reason": f"状态栏截图失败：{type(e).__name__}: {e}"}
    hstrip = max(34, int(im.height * 0.05))
    crop = im.crop((0, max(0, im.height - hstrip), min(im.width, int(im.width * 0.65)), im.height))
    scale = 2.0
    try:
        crop = crop.resize((max(1, int(crop.width * scale)), max(1, int(crop.height * scale))))
    except Exception:
        scale = 1.0
    try:
        items = ocr_image(crop)
    except Exception as e:
        return {"ok": False, "text": "", "reason": f"状态栏 OCR 失败：{type(e).__name__}: {e}"}
    texts = [str(t) for t, _b, _c in items if str(t or "").strip()]
    raw = " ".join(texts)
    norm = norm_text(raw)
    target = norm_text(list_name)
    mod = norm_text("操作模块")
    ok = bool(target and mod in norm and target in norm and norm.find(target) > norm.find(mod))
    # 防止状态栏是 “操作模块:原料领用出库列表” 但 OCR 把列表名与其它文字拼一起：允许中间少量字符
    if not ok and target and mod in norm:
        pos = norm.find(mod) + len(mod)
        seg = norm[pos:pos + len(target) + 12]
        ok = target in seg
    return {"ok": bool(ok), "text": raw[:300], "reason": "" if ok else
            f"状态栏未出现『操作模块:{list_name}』（OCR：{raw[:120] or '空'}）"}