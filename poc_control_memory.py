# -*- coding: utf-8 -*-
"""页面控件记忆库。

首次进入某个方向页面（列表页/单据页）时，用 UIA 扫描控件位置、类型、名称、
AutomationId 以及当前能看到的下拉可选值，写入本地 data/poc_control_memory.json。
之后优先用记忆里的相对位置+类型核对控件；位置/类型对不上再回退到原有定位逻辑，
并在回退成功后更新记忆库，避免页面小改动后一直用旧记录。
"""
import json
import os
import time

try:
    from poc_paths import cfg as _cfg_path
except Exception:
    def _cfg_path(name, create=True):
        return os.path.join(os.path.dirname(os.path.abspath(__file__)), name)

MEMORY_PATH = _cfg_path("poc_control_memory.json")

_OPTION_TYPES = ("ListItemControl", "TreeItemControl", "MenuItemControl")
_KEEP_TYPES = (
    "EditControl", "ComboBoxControl", "ButtonControl", "TextControl",
    "DataItemControl", "CheckBoxControl", "RadioButtonControl", "TabItemControl",
    "ToolBarControl", "ListControl", "TreeControl", "TableControl", "DocumentControl",
)


def _box(ctrl):
    try:
        r = ctrl.BoundingRectangle
        if r is None:
            return None
        l, t, rr, b = int(r.left), int(r.top), int(r.right), int(r.bottom)
        if rr <= l or b <= t:
            return None
        return l, t, rr - l, b - t
    except Exception:
        return None


def _value(ctrl):
    try:
        v = ctrl.GetValuePattern().Value
        if v is not None and str(v).strip() != "":
            return str(v).strip()[:200]
    except Exception:
        pass
    try:
        v = ctrl.GetLegacyIAccessiblePattern().Value
        if v is not None and str(v).strip() != "":
            return str(v).strip()[:200]
    except Exception:
        pass
    return ""


def _control_key(ctrl):
    try:
        aid = str(ctrl.AutomationId or "").strip()
        if aid:
            return "aid:" + aid
        nm = str(ctrl.Name or "").strip()
        typ = str(ctrl.ControlTypeName or "").strip()
        if nm:
            return f"{typ}:{nm}"[:160]
        return ""
    except Exception:
        return ""


def _walk(ctrl, depth, max_depth, out):
    if depth > max_depth:
        return
    try:
        children = ctrl.GetChildren()
    except Exception:
        children = []
    for ch in children:
        try:
            out.append((ch, depth + 1))
        except Exception:
            pass
        _walk(ch, depth + 1, max_depth, out)


def scan_controls(scope, max_depth=10, max_nodes=1200):
    """扫描 scope 下可见控件，返回 (controls, dropdowns)。"""
    controls = []
    dropdowns = {}
    if scope is None:
        return controls, dropdowns
    nodes = []
    _walk(scope, 0, max_depth, nodes)
    seen = set()
    for ctrl, _d in nodes[:max_nodes]:
        try:
            b = _box(ctrl)
            if not b:
                continue
            key = _control_key(ctrl)
            if not key or key in seen:
                continue
            typ = str(ctrl.ControlTypeName or "").strip()
            if typ == "DataItemControl" and " row " not in str(ctrl.Name or ""):
                # 表头/字段 DataItem 仍保留，普通网格行由 key 区分（Name 含行号）
                pass
            if typ not in _KEEP_TYPES and typ not in _OPTION_TYPES:
                continue
            seen.add(key)
            opts = []
            if typ in ("ComboBoxControl", "ListControl", "TreeControl"):
                for ch, _x in nodes:
                    try:
                        ct = str(ch.ControlTypeName or "")
                        nm = str(ch.Name or "").strip()
                        if ct in _OPTION_TYPES and nm and nm not in opts:
                            opts.append(nm[:120])
                    except Exception:
                        pass
            if opts:
                dropdowns[key] = opts[:80]
            rec = {
                "key": key,
                "name": str(ctrl.Name or "").strip()[:160],
                "aid": str(ctrl.AutomationId or "").strip(),
                "type": typ,
                "rel": list(b),
                "value": _value(ctrl),
            }
            if opts:
                rec["options"] = opts[:80]
            controls.append(rec)
        except Exception:
            continue
    return controls, dropdowns


class ControlMemory:
    def __init__(self, path: str = MEMORY_PATH):
        self.path = path
        self.data = {}
        self.stats = {"hit": 0, "fallback": 0, "scan": 0}
        self._load()

    def _load(self):
        try:
            if os.path.exists(self.path):
                with open(self.path, "r", encoding="utf-8") as f:
                    d = json.load(f) or {}
                if isinstance(d, dict):
                    self.data = d
        except Exception:
            self.data = {}
        self.data.setdefault("pages", {})
        self.stats = dict(self.data.get("stats") or {"hit": 0, "fallback": 0, "scan": 0})

    def _save(self):
        try:
            d = os.path.dirname(os.path.abspath(self.path))
            if d:
                os.makedirs(d, exist_ok=True)
            self.data["stats"] = dict(self.stats)
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
                f.flush()
                try:
                    os.fsync(f.fileno())
                except Exception:
                    pass
            os.replace(tmp, self.path)
        except Exception:
            pass

    @property
    def pages(self):
        if not isinstance(self.data.get("pages"), dict):
            self.data["pages"] = {}
        return self.data["pages"]

    def get_page(self, page: str):
        rec = self.pages.get(str(page or ""))
        return rec if isinstance(rec, dict) else {}

    def control_map(self, page: str):
        rec = self.get_page(page)
        out = {}
        for c in rec.get("controls") or []:
            try:
                if c.get("key"):
                    out[c["key"]] = c
            except Exception:
                pass
        return out

    def find(self, page: str, key: str):
        return self.control_map(page).get(str(key or ""), {})

    def remember_page(self, page: str, scope, note: str = ""):
        """首次/页面结构变化时全量扫描并写入记忆库。"""
        controls, dropdowns = scan_controls(scope)
        wb = _box(scope) or (0, 0, 0, 0)
        old = self.get_page(page)
        rec = {
            "page": str(page),
            "updated": time.strftime("%Y-%m-%d %H:%M:%S"),
            "note": str(note or ""),
            "window": {
                "title": str(getattr(scope, "Name", "") or "")[:160],
                "width": wb[2], "height": wb[3],
            },
            "controls": controls,
            "dropdowns": dropdowns,
            "scan_count": int(old.get("scan_count", 0)) + 1,
            "reuse_count": int(old.get("reuse_count", 0)),
        }
        self.pages[str(page)] = rec
        self.stats["scan"] = int(self.stats.get("scan", 0)) + 1
        self._save()
        return rec

    def page_matches(self, page: str, scope, tol: int = 20, min_ratio: float = 0.5):
        """页面尺寸接近且记忆控件当前仍能找到多数时，视为命中记忆库。"""
        rec = self.get_page(page)
        if not rec or not rec.get("controls"):
            return {}
        wb = _box(scope)
        if not wb:
            return {}
        win = rec.get("window") or {}
        try:
            if abs(int(win.get("width", 0)) - wb[2]) > tol or abs(int(win.get("height", 0)) - wb[3]) > tol:
                return {}
        except Exception:
            return {}
        cur_controls, _ = scan_controls(scope)
        cur_keys = {c.get("key") for c in cur_controls if c.get("key")}
        old_keys = [c.get("key") for c in rec.get("controls") or [] if c.get("key")]
        if not old_keys:
            return {}
        hit_n = sum(1 for k in old_keys if k in cur_keys)
        if hit_n / float(len(old_keys)) < float(min_ratio):
            return {}
        rec["reuse_count"] = int(rec.get("reuse_count", 0)) + 1
        rec["last_reused"] = time.strftime("%Y-%m-%d %H:%M:%S")
        self.pages[str(page)] = rec
        self.stats["hit"] = int(self.stats.get("hit", 0)) + 1
        self._save()
        return rec

    def remember_control(self, page: str, key: str, ctrl, scope=None, options=None):
        """回退定位成功后更新单条记忆。"""
        if ctrl is None or not key:
            return
        b = _box(ctrl)
        if not b:
            return
        rec = self.get_page(page)
        if not rec:
            rec = {"page": str(page), "controls": [], "dropdowns": {},
                   "scan_count": 0, "reuse_count": 0}
        controls = list(rec.get("controls") or [])
        item = {
            "key": str(key),
            "name": str(getattr(ctrl, "Name", "") or "").strip()[:160],
            "aid": str(getattr(ctrl, "AutomationId", "") or "").strip(),
            "type": str(getattr(ctrl, "ControlTypeName", "") or "").strip(),
            "rel": list(b),
            "value": _value(ctrl),
        }
        if options:
            item["options"] = list(options)[:80]
            rec.setdefault("dropdowns", {})[str(key)] = list(options)[:80]
        replaced = False
        for i, old in enumerate(controls):
            if str(old.get("key")) == str(key):
                controls[i] = item
                replaced = True
                break
        if not replaced:
            controls.append(item)
        rec["controls"] = controls
        rec["updated"] = time.strftime("%Y-%m-%d %H:%M:%S")
        self.pages[str(page)] = rec
        self._save()

    def remember_dropdown(self, page: str, label: str, options):
        opts = []
        for x in options or []:
            s = str(x or "").strip()
            if s and s not in opts:
                opts.append(s[:120])
        if not opts:
            return
        rec = self.get_page(page)
        if not rec:
            rec = {"page": str(page), "controls": [], "dropdowns": {}}
        ds = rec.setdefault("dropdowns", {})
        old = ds.get(str(label)) or []
        merged = list(old)
        for s in opts:
            if s not in merged:
                merged.append(s)
        ds[str(label)] = merged[:80]
        rec["updated"] = time.strftime("%Y-%m-%d %H:%M:%S")
        self.pages[str(page)] = rec
        self._save()

    def locate(self, page: str, key: str, scope, locator_fn=None):
        """优先按记忆中的相对位置+类型取控件；对不上就回退 locator_fn 并回写记忆。
        返回 (ctrl, source)，source 为 memory / fallback / none。"""
        b = _box(scope)
        entry = self.find(page, key)
        if entry and b:
            try:
                import uiautomation as auto
                rel = entry.get("rel") or []
                if len(rel) == 4:
                    x = b[0] + int(rel[0]) + int(rel[2]) // 2
                    y = b[1] + int(rel[1]) + int(rel[3]) // 2
                    getter = getattr(auto, "ControlFromPoint", None)
                    if getter is not None and x > 0 and y > 0:
                        cur = getter(x, y)
                        if cur is not None:
                            ok_type = (not entry.get("type")) or (cur.ControlTypeName == entry.get("type"))
                            cur_aid = str(getattr(cur, "AutomationId", "") or "").strip()
                            cur_name = str(getattr(cur, "Name", "") or "").strip()
                            ok_id = (not entry.get("aid")) or (cur_aid == entry.get("aid"))
                            ok_name = (not entry.get("name")) or (cur_name == entry.get("name"))
                            if ok_type and (ok_id and ok_name):
                                # 相对位置也要大致吻合，防止同类型控件在别的行被误认
                                cb = _box(cur)
                                if cb and abs(cb[0] - (b[0] + int(rel[0]))) <= 24 \
                                        and abs(cb[1] - (b[1] + int(rel[1]))) <= 24 \
                                        and abs(cb[2] - int(rel[2])) <= 36:
                                    self.stats["hit"] = int(self.stats.get("hit", 0)) + 1
                                    return cur, "memory"
            except Exception:
                pass
        ctrl = None
        if locator_fn is not None:
            try:
                ctrl = locator_fn()
            except Exception:
                ctrl = None
        if ctrl is not None:
            self.stats["fallback"] = int(self.stats.get("fallback", 0)) + 1
            try:
                self.remember_control(page, key, ctrl, scope=scope)
            except Exception:
                pass
            return ctrl, "fallback"
        return None, "none"