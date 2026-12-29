# -*- coding: utf-8 -*-
"""日志 / 截图 / 缓存管理（分日期归档、成功失败分离、手动清理、自动清理、容量防护）。

目录结构（缓存根 = `<仓库>/_poc_data`）：
  logs/YYYY-MM-DD/运行日志_YYYYMMDD.txt       运行日志（按日期子目录）
  logs/YYYY-MM-DD/adjust_error.log            异常堆栈
  logs/YYYY-MM-DD/自动清理.txt                每次自动清理一行记录
  screenshots/success/YYYY-MM-DD/<run_id>/成功截图_时间_批号_tag.png   成功截屏（保留期短）
  screenshots/fail/YYYY-MM-DD/<run_id>/失败截图_时间_批号_原因.png     失败截屏（保留期长，便于回溯）
  archive/                                    归档 zip / 旧日志归档

清理缓存只允许删除 screenshots/、logs/、archive/ 下的文件；绝不触碰
`data/poc_task_progress.json`、POC 配置、任务清单、checkpoint 等，避免断点续跑失效。
"""
from __future__ import annotations

import json
import os
import re
import shutil
import time
import zipfile
from datetime import datetime, timedelta

import poc_enhance as enh

HERE = os.path.dirname(os.path.abspath(__file__))
CACHE_ROOT = getattr(enh, "DATA_DIR", os.path.join(HERE, "_poc_data"))
# 旧常量：LOG_DIR 仍指向日志根，便于兼容既有调用
LOG_DIR = getattr(enh, "LOG_DIR", os.path.join(CACHE_ROOT, "logs"))
LOG_ROOT = LOG_DIR
SHOT_ROOT = os.path.join(CACHE_ROOT, "screenshots")
SUCCESS_SUBDIR = "success"
FAIL_SUBDIR = "fail"
VERIFY_SUBDIR = "verify"   # 开启「保留核对截图」时保存的列表核对截图（7天，随清理缓存删除）
ARCHIVE_ROOT = os.path.join(CACHE_ROOT, "archive")
ARCHIVE_DIRNAME = "archive"  # 兼容旧引用（logs/archive）；新归档统一放 ARCHIVE_ROOT
RUN_STATE_FILE = os.path.join(CACHE_ROOT, "current_run.json")
IMG_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".webp")
LOG_EXT = (".txt", ".log", ".csv", ".jsonl")

DEFAULT_RETENTION = {
    "log_retention_days": 30,
    "shot_retention_days": 7,       # 成功截屏（保留更短）
    "fail_shot_retention_days": 30,  # 失败截屏（留更久）
    "verify_shot_retention_days": 7,  # 核对截图（设置开启时才保存，保留7天）
    "keep_recent_runs": 0,          # 0 = 不按运行次数限制；>0 只保留最近 N 次运行的记录
    "auto_archive_before_delete": True,
    "cache_limit_mb": 500,
}
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_ZIP_TIME_RE = re.compile(r"^\d{8}_\d{6}$")


def _ensure_dir(path: str) -> str:
    try:
        os.makedirs(path, exist_ok=True)
    except Exception:
        pass
    return path


def ensure_log_dir(log_dir: str = None) -> str:
    """返回日志根目录并确保存在（日期子目录在实际写文件时创建）。"""
    root = log_dir or LOG_ROOT
    _ensure_dir(root)
    return root


def _date_str(ts: float = None) -> str:
    return datetime.fromtimestamp(ts if ts is not None else time.time()).strftime("%Y-%m-%d")


def _compact_day(day: str) -> str:
    return (day or "").replace("-", "")


def log_date_dir(day: str = None, log_dir: str = None) -> str:
    return os.path.join(ensure_log_dir(log_dir), day or _date_str())


def current_log_path(day: str = None, log_dir: str = None) -> str:
    """当天运行日志：<log_root>/YYYY-MM-DD/运行日志_YYYYMMDD.txt"""
    day = day or _date_str()
    d = log_date_dir(day, log_dir)
    _ensure_dir(d)
    return os.path.join(d, f"运行日志_{_compact_day(day)}.txt")


def error_log_path(log_dir: str = None) -> str:
    d = log_date_dir(None, log_dir)
    _ensure_dir(d)
    return os.path.join(d, "adjust_error.log")


def auto_clean_log_path(day: str = None, log_dir: str = None) -> str:
    d = log_date_dir(day, log_dir)
    _ensure_dir(d)
    return os.path.join(d, "自动清理.txt")


# ---------------------------------------------------------------- 运行标识
def new_run_id() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def begin_run(run_id: str = None) -> str:
    """登记本次运行 id，供成功/失败截图归入同一 run 目录与“本次运行截图”统计。"""
    rid = run_id or new_run_id()
    try:
        _ensure_dir(CACHE_ROOT)
        tmp = RUN_STATE_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"run_id": rid, "date": _date_str(), "started": datetime.now().isoformat(timespec="seconds")},
                      f, ensure_ascii=False)
        os.replace(tmp, RUN_STATE_FILE)
    except Exception:
        pass
    return rid


def current_run_id(create: bool = False) -> str:
    try:
        with open(RUN_STATE_FILE, "r", encoding="utf-8") as f:
            rid = (json.load(f) or {}).get("run_id")
            if rid:
                return str(rid)
    except Exception:
        pass
    return begin_run() if create else ""


def success_dir(day: str = None, run_id: str = None, shot_root: str = None) -> str:
    root = shot_root or SHOT_ROOT
    return os.path.join(root, SUCCESS_SUBDIR, day or _date_str(), run_id or current_run_id(create=True) or "ad_hoc")


def fail_dir(day: str = None, run_id: str = None, shot_root: str = None) -> str:
    root = shot_root or SHOT_ROOT
    return os.path.join(root, FAIL_SUBDIR, day or _date_str(), run_id or current_run_id(create=True) or "ad_hoc")


def verify_dir(day: str = None, run_id: str = None, shot_root: str = None) -> str:
    root = shot_root or SHOT_ROOT
    return os.path.join(root, VERIFY_SUBDIR, day or _date_str(), run_id or current_run_id(create=True) or "ad_hoc")


def _safe_name(text: str, max_len: int = 40) -> str:
    s = str(text or "").strip().replace("\n", " ").replace("\r", " ")
    s = re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_")
    return s[:max_len] or "未知"


# ---------------------------------------------------------------- 截图
def _grab_image(region=None, poc_hwnd=None):
    try:
        import pyautogui
    except Exception:
        return None
    try:
        if region is None and poc_hwnd:
            try:
                import win32gui
                l, t, r, b = win32gui.GetWindowRect(int(poc_hwnd))
                if r - l > 80 and b - t > 80:
                    region = (l, t, r - l, b - t)
            except Exception:
                region = None
        if region is not None:
            return pyautogui.screenshot(region=tuple(int(v) for v in region))
        return pyautogui.screenshot()
    except Exception:
        return None


def save_success_shot(image, batch: str = "", tag: str = "", run_id: str = None,
                      shot_root: str = None) -> str:
    if image is None:
        return ""
    day = _date_str()
    d = success_dir(day, run_id, shot_root)
    _ensure_dir(d)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    parts = ["成功截图", ts]
    if batch:
        parts.append(_safe_name(batch, 24))
    if tag:
        parts.append(_safe_name(tag, 28))
    path = os.path.join(d, "_".join(parts) + ".png")
    try:
        image.save(path)
        return path
    except Exception:
        return ""


def capture_success_shot(region=None, tag: str = "", batch: str = "", poc_hwnd=None,
                         run_id: str = None, shot_root: str = None) -> str:
    im = _grab_image(region=region, poc_hwnd=poc_hwnd)
    if im is None:
        return ""
    return save_success_shot(im, batch=batch, tag=tag, run_id=run_id, shot_root=shot_root)


def save_failure_image(image, batch: str = "", reason: str = "", log_dir: str = None,
                       prefix: str = "失败截图", run_id: str = None, shot_root: str = None) -> str:
    """把已经在内存里的截图直接存进错误包（失败/存疑截图，保留30天）；不重新截屏。"""
    if image is None:
        return ""
    day = _date_str()
    d = fail_dir(day, run_id, shot_root)
    _ensure_dir(d)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    parts = [prefix or "失败截图", ts]
    if batch:
        parts.append(_safe_name(batch, 24))
    parts.append(_safe_name(reason or "未知原因", 48))
    path = os.path.join(d, "_".join(parts) + ".png")
    try:
        image.save(path)
        return path
    except Exception:
        return ""


def save_verify_shot(image, list_name: str = "", tag: str = "", run_id: str = None,
                     shot_root: str = None) -> str:
    """设置开启「保留核对截图」时保存列表核对截图到 screenshots/verify（保留7天，随清理缓存删除）。"""
    if image is None:
        return ""
    day = _date_str()
    d = verify_dir(day, run_id, shot_root)
    _ensure_dir(d)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    parts = ["核对截图", ts]
    if list_name:
        parts.append(_safe_name(list_name, 24))
    if tag:
        parts.append(_safe_name(tag, 36))
    path = os.path.join(d, "_".join(parts) + ".png")
    try:
        image.save(path)
        return path
    except Exception:
        return ""


def capture_failure_shot(batch: str = "", reason: str = "", log_dir: str = None,
                         poc_hwnd=None, prefix: str = "失败截图", run_id: str = None,
                         shot_root: str = None, region=None) -> str:
    """截取 POC 窗口（取不到则全屏），存到 screenshots/fail/YYYY-MM-DD/<run_id>/，
    文件名含时间、批号、失败原因；与日志同处缓存根下、按日期对应。"""
    im = _grab_image(region=region, poc_hwnd=poc_hwnd)
    if im is None:
        return ""
    day = _date_str()
    d = fail_dir(day, run_id, shot_root)
    _ensure_dir(d)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    parts = [prefix or "失败截图", ts]
    if batch:
        parts.append(_safe_name(batch, 24))
    parts.append(_safe_name(reason or "未知原因", 48))
    path = os.path.join(d, "_".join(parts) + ".png")
    try:
        im.save(path)
        return path
    except Exception:
        return ""


# ---------------------------------------------------------------- 错误事件 / zip
def append_error_event(text: str, log_dir: str = None) -> str:
    path = os.path.join(log_date_dir(None, log_dir), "本次错误记录.txt")
    _ensure_dir(os.path.dirname(path))
    try:
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {text}\n")
    except Exception:
        pass
    return path


def export_error_zip(out_dir: str, run_lines=None, shot_paths=None, extra_note: str = "",
                     log_dir: str = None) -> str:
    """把本次运行日志片段 + 失败截图 + 错误事件打包，文件名带日期时间。"""
    out_dir = out_dir or os.path.join(HERE, "error_exports")
    _ensure_dir(out_dir)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    zip_path = os.path.join(out_dir, f"本次错误_{ts}.zip")
    shot_paths = [p for p in (shot_paths or []) if p and os.path.isfile(p)]
    try:
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            lines = list(run_lines or [])
            zf.writestr("运行日志片段.txt", "\n".join(str(x) for x in lines) if lines else "（本次无日志缓冲）")
            ev = os.path.join(log_date_dir(None, log_dir), "本次错误记录.txt")
            if os.path.isfile(ev):
                zf.write(ev, os.path.basename(ev))
            if extra_note:
                zf.writestr("说明.txt", str(extra_note))
            for p in shot_paths:
                arc = os.path.join("失败截图", os.path.basename(p))
                if arc in zf.namelist():
                    base, ext = os.path.splitext(arc)
                    arc = f"{base}_{len(zf.namelist())}{ext}"
                zf.write(p, arc)
        return zip_path
    except Exception:
        return ""


def open_log_file(path: str, locate: bool = True):
    """系统默认程序打开日志；并在资源管理器中定位到该文件。"""
    path = os.path.abspath(path or "")
    if not os.path.isfile(path):
        parent = os.path.dirname(path)
        if os.path.isdir(parent):
            os.startfile(parent)  # noqa
            return
        raise FileNotFoundError(path)
    if hasattr(os, "startfile"):
        os.startfile(path)  # noqa
        if locate:
            try:
                os.system(f'explorer /select,"{path}"')
            except Exception:
                pass
    else:
        import subprocess
        cmd = ["open", "-R", path] if locate else ["open", path]
        subprocess.Popen(cmd)


# ---------------------------------------------------------------- 扫描 / 统计
def _walk_files(root: str, exts=None):
    out = []
    if not root or not os.path.isdir(root):
        return out
    for dirpath, _dirs, files in os.walk(root):
        for fn in files:
            if exts and not fn.lower().endswith(tuple(exts)):
                continue
            p = os.path.join(dirpath, fn)
            try:
                st = os.stat(p)
                out.append({"path": p, "name": fn, "size": st.st_size, "mtime": st.st_mtime})
            except OSError:
                pass
    return out


def _dir_stats(files):
    total = sum(f["size"] for f in files)
    return {"files": len(files), "bytes": total, "mb": round(total / (1024 * 1024), 2)}


def dir_stats(path: str) -> dict:
    st = _dir_stats(_walk_files(path))
    st["path"] = path
    return st


def list_log_files(log_root: str = None):
    """logs/ 下全部日志（排除 archive 子目录，归档另算）。"""
    root = log_root or LOG_ROOT
    files = _walk_files(root, LOG_EXT)
    arc = os.path.join(root, ARCHIVE_DIRNAME)
    return [f for f in files if not os.path.abspath(f["path"]).startswith(os.path.abspath(arc) + os.sep)]


def list_shot_files(shot_root: str = None, kind: str = None):
    root = shot_root or SHOT_ROOT
    files = _walk_files(root, IMG_EXT)
    if kind in (SUCCESS_SUBDIR, FAIL_SUBDIR, VERIFY_SUBDIR):
        files = [f for f in files if os.sep + kind + os.sep in f["path"]]
    return files


def list_archive_files(archive_root: str = None):
    root = archive_root or ARCHIVE_ROOT
    return _walk_files(root)


def run_shot_files(run_id: str = None, shot_root: str = None, day: str = None):
    """某次运行的截图（成功 + 失败，可按日期限定；不传 day 则全部日期）。"""
    rid = run_id or current_run_id()
    if not rid:
        return []
    root = shot_root or SHOT_ROOT
    res = []
    days = [day] if day else sorted(
        {d for kind in (SUCCESS_SUBDIR, FAIL_SUBDIR, VERIFY_SUBDIR)
         for d in (os.listdir(os.path.join(root, kind)) if os.path.isdir(os.path.join(root, kind)) else [])
         if _DATE_RE.match(d)})
    for kind in (SUCCESS_SUBDIR, FAIL_SUBDIR, VERIFY_SUBDIR):
        for d in days:
            rdir = os.path.join(root, kind, d, rid)
            res.extend(_walk_files(rdir, IMG_EXT))
    return res


def cache_overview(run_id: str = None, shot_root: str = None, log_root: str = None,
                   archive_root: str = None) -> dict:
    """给“清理缓存”弹窗与常驻占用显示用：四类对象的文件数与容量 + 总计。"""
    shot_root = shot_root or SHOT_ROOT
    log_root = log_root or LOG_ROOT
    archive_root = archive_root or ARCHIVE_ROOT
    logs = list_log_files(log_root)
    # 兼容旧 archive 在 logs/archive 的情况
    legacy_arc = _walk_files(os.path.join(log_root, ARCHIVE_DIRNAME))
    shots = list_shot_files(shot_root)
    archives = list_archive_files(archive_root) + legacy_arc
    run_shots = run_shot_files(run_id, shot_root)
    total_files = len(list({f["path"] for f in logs + shots + archives}))
    total_bytes = sum(f["size"] for f in logs + shots + archives)
    return {
        "run_shots": dict(_dir_stats(run_shots), path=shot_root, run_id=run_id or current_run_id()),
        "logs": dict(_dir_stats(logs), path=log_root),
        "shots": dict(_dir_stats(shots), path=shot_root),
        "archive": dict(_dir_stats(archives), path=archive_root),
        "total_files": total_files,
        "total_bytes": total_bytes,
        "total_mb": round(total_bytes / (1024 * 1024), 2),
        "limit_mb": float(DEFAULT_RETENTION["cache_limit_mb"]),
        "cache_mb": round(sum(f["size"] for f in logs + shots) / (1024 * 1024), 2),
    }


# ---------------------------------------------------------------- 归档 / 删除
def _remove_files(files) -> dict:
    deleted, freed = 0, 0
    dirs = set()
    for f in files:
        p = f["path"] if isinstance(f, dict) else f
        try:
            if os.path.isfile(p):
                sz = os.path.getsize(p)
                os.remove(p)
                deleted += 1
                freed += sz
                dirs.add(os.path.dirname(p))
        except OSError:
            pass
    # 清掉空目录
    for d in sorted(dirs, key=len, reverse=True):
        cur = d
        while cur and os.path.isdir(cur) and not os.listdir(cur):
            try:
                os.rmdir(cur)
            except OSError:
                break
            cur = os.path.dirname(cur)
    return {"deleted_files": deleted, "deleted_bytes": freed,
            "deleted_mb": round(freed / (1024 * 1024), 2)}


def _zip_files(files, zip_path: str, arc_prefix: str = "") -> bool:
    """打包并在确认 zip 可读、条目齐全后才返回 True（失败由调用方保留原文件）。"""
    if not files:
        return True
    _ensure_dir(os.path.dirname(zip_path))
    try:
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for f in files:
                p = f["path"] if isinstance(f, dict) else f
                if not os.path.isfile(p):
                    continue
                arc = os.path.join(arc_prefix, os.path.basename(p)) if arc_prefix else os.path.basename(p)
                if arc in zf.namelist():
                    base, ext = os.path.splitext(arc)
                    arc = f"{base}_{len(zf.namelist())}{ext}"
                zf.write(p, arc)
        with zipfile.ZipFile(zip_path, "r") as zf:
            if zf.testzip() is not None:
                return False
            if not zf.namelist():
                return False
        return True
    except Exception:
        try:
            if os.path.isfile(zip_path) and os.path.getsize(zip_path) == 0:
                os.remove(zip_path)
        except OSError:
            pass
        return False


def archive_and_clear(log_dir: str = None, clear_current: bool = True) -> dict:
    """清理日志前归档：按日期移动到 archive/YYYYMMDD_HHMMSS/ 下，清空当天运行日志。"""
    root = ensure_log_dir(log_dir)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest_root = os.path.join(ARCHIVE_ROOT, ts)
    moved, cleared = [], []
    today_file = os.path.abspath(current_log_path(None, root))
    for f in list_log_files(root):
        p = f["path"]
        if clear_current and os.path.abspath(p) == today_file:
            try:
                open(p, "w", encoding="utf-8").close()
                cleared.append(p)
            except OSError:
                pass
            continue
        day = _date_str(f["mtime"])
        dest_dir = _ensure_dir(os.path.join(dest_root, day))
        dest = os.path.join(dest_dir, f["name"])
        try:
            if os.path.exists(dest):
                dest = os.path.join(dest_dir, f"{os.path.splitext(f['name'])[0]}_{int(f['mtime'])}{os.path.splitext(f['name'])[1]}")
            shutil.move(p, dest)
            moved.append(dest)
        except OSError:
            pass
    return {"moved": moved, "archive": dest_root, "cleared": cleared}


def cleanup_old_logs(days: int = 30, log_dir: str = None, archive_first: bool = True) -> dict:
    """兼容旧接口：清理超过 N 天的日志（可先归档）。"""
    root = ensure_log_dir(log_dir)
    cutoff = time.time() - max(1, int(days)) * 86400
    expired = [f for f in list_log_files(root) if f["mtime"] < cutoff]
    archived = ""
    if archive_first and expired and _zip_files(expired, os.path.join(ARCHIVE_ROOT, f"旧日志_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"), "logs"):
        archived = os.path.join(ARCHIVE_ROOT)
    res = _remove_files(expired)
    res["archived"] = archived
    return res


# ---------------------------------------------------------------- 手动清理缓存
CACHE_TARGETS = ("run_shots", "logs", "shots", "archive")


def cache_target_files(targets, run_id: str = None, shot_root: str = None, log_root: str = None,
                       archive_root: str = None):
    """勾选清理对象对应的文件清单（去重），用于弹窗二次确认时精确计算「将删除 X 个文件、共 Y MB」。"""
    shot_root = shot_root or SHOT_ROOT
    log_root = log_root or LOG_ROOT
    archive_root = archive_root or ARCHIVE_ROOT
    tg = [t for t in (targets or []) if t in CACHE_TARGETS]
    files = []
    if "run_shots" in tg:
        files.extend(run_shot_files(run_id, shot_root))
    if "logs" in tg:
        files.extend(list_log_files(log_root))
        files.extend(_walk_files(os.path.join(log_root, ARCHIVE_DIRNAME)))
    if "shots" in tg:
        files.extend(list_shot_files(shot_root))
    if "archive" in tg:
        files.extend(list_archive_files(archive_root))
    uniq = {}
    for f in files:
        uniq[os.path.abspath(f["path"])] = f
    return list(uniq.values())


def clean_cache(targets, run_id: str = None, shot_root: str = None, log_root: str = None,
                archive_root: str = None, archive_first: bool = False) -> dict:
    """按勾选对象删除：本次运行截图 / 全部日志 / 全部截图 / 归档目录。
    只动日志和截图及 archive；绝不触碰进度文件、配置、任务清单。"""
    shot_root = shot_root or SHOT_ROOT
    log_root = log_root or LOG_ROOT
    archive_root = archive_root or ARCHIVE_ROOT
    tg = [t for t in (targets or []) if t in CACHE_TARGETS]
    files = cache_target_files(tg, run_id, shot_root, log_root, archive_root)
    archived_zip = ""
    if archive_first and files and any(t in tg for t in ("logs", "shots", "archive", "run_shots")):
        z = os.path.join(archive_root, f"手动清理_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip")
        if _zip_files(files, z, "cache"):
            archived_zip = z
    res = _remove_files(files)
    res["targets"] = tg
    res["archived_zip"] = archived_zip
    return res


# ---------------------------------------------------------------- 自动清理 + 容量防护
def _day_dirs(root: str):
    """返回 [(date_str, path)]（按日期子目录）。"""
    out = []
    if not os.path.isdir(root):
        return out
    for name in os.listdir(root):
        if _DATE_RE.match(name):
            out.append((name, os.path.join(root, name)))
    return sorted(out)


def _run_dirs(shot_root: str):
    """全部运行目录：[(run_id, path, latest_mtime, kind, date)]"""
    out = []
    seen = {}
    for kind in (SUCCESS_SUBDIR, FAIL_SUBDIR, VERIFY_SUBDIR):
        kroot = os.path.join(shot_root, kind)
        for day, dpath in _day_dirs(kroot):
            for rid in os.listdir(dpath):
                rdir = os.path.join(dpath, rid)
                if not os.path.isdir(rdir):
                    continue
                files = _walk_files(rdir)
                if not files:
                    continue
                mt = max(f["mtime"] for f in files)
                key = rid
                if key not in seen:
                    seen[key] = {"run_id": rid, "dirs": [], "paths": [], "latest": mt,
                                 "dates": set(), "kinds": set()}
                seen[key]["dirs"].append(rdir)
                seen[key]["paths"].extend(files)
                seen[key]["latest"] = max(seen[key]["latest"], mt)
                seen[key]["dates"].add(day)
                seen[key]["kinds"].add(kind)
    out = sorted(seen.values(), key=lambda x: x["latest"], reverse=True)
    return out


def _prune_empty_dirs(root: str):
    if not os.path.isdir(root):
        return
    for dirpath, _dirs, _files in os.walk(root, topdown=False):
        try:
            if dirpath != root and not os.listdir(dirpath):
                os.rmdir(dirpath)
        except OSError:
            pass


def enforce_capacity(limit_mb: float, shot_root: str = None, log_root: str = None) -> dict:
    """缓存（截图+日志）超过上限时，从最旧文件开始删，直到降到上限的 90% 以内。"""
    shot_root = shot_root or SHOT_ROOT
    log_root = log_root or LOG_ROOT
    files = list_shot_files(shot_root) + list_log_files(log_root)
    total = sum(f["size"] for f in files)
    limit = float(limit_mb or 0)
    if limit <= 0 or total <= limit * 1024 * 1024:
        return {"triggered": False, "deleted_files": 0, "deleted_bytes": 0, "deleted_mb": 0.0,
                "before_mb": round(total / (1024 * 1024), 2), "after_mb": round(total / (1024 * 1024), 2)}
    target_bytes = int(limit * 1024 * 1024 * 0.9)
    files.sort(key=lambda f: f["mtime"])
    to_del, freed = [], 0
    for f in files:
        if total - freed <= target_bytes:
            break
        to_del.append(f)
        freed += f["size"]
    res = _remove_files(to_del)
    _prune_empty_dirs(shot_root)
    _prune_empty_dirs(log_root)
    res.update({"triggered": True, "before_mb": round(total / (1024 * 1024), 2),
                "after_mb": round((total - freed) / (1024 * 1024), 2)})
    return res


def auto_clean(settings: dict = None, now: float = None, shot_root: str = None, log_root: str = None,
               archive_root: str = None) -> dict:
    """定时自动清理：日志、成功截图、失败截图分别按保留天数；可按最近 N 次运行保留；
    可选先打包 zip 到 archive 确认成功后再删；达到容量上限自动删最旧文件。
    每次运行结束写一行日志（清理时间、删除文件数、释放空间）。返回结果 dict。"""
    cfg = dict(DEFAULT_RETENTION)
    cfg.update({k: v for k, v in (settings or {}).items() if v is not None})
    shot_root = shot_root or SHOT_ROOT
    log_root = log_root or LOG_ROOT
    archive_root = archive_root or ARCHIVE_ROOT
    now_ts = now if now is not None else time.time()
    now_dt = datetime.fromtimestamp(now_ts)

    def cutoff(days):
        try:
            days = max(0, int(days))
        except Exception:
            days = 30
        return now_ts - days * 86400

    expired = []
    reasons = []

    # 1) 日志过期
    log_cut = cutoff(cfg["log_retention_days"])
    for f in list_log_files(log_root):
        if f["mtime"] < log_cut:
            expired.append(f)
            reasons.append(("logs", f["path"]))
    # 2) 成功截屏过期（保留期更短）
    succ_cut = cutoff(cfg["shot_retention_days"])
    for f in list_shot_files(shot_root, SUCCESS_SUBDIR):
        if f["mtime"] < succ_cut:
            expired.append(f)
            reasons.append(("success", f["path"]))
    # 3) 失败截屏过期（留更久）
    fail_cut = cutoff(cfg["fail_shot_retention_days"])
    for f in list_shot_files(shot_root, FAIL_SUBDIR):
        if f["mtime"] < fail_cut:
            expired.append(f)
            reasons.append(("fail", f["path"]))
    # 3b) 核对截图过期（设置开启时保存的列表核对截图，固定保留7天）
    verify_cut = cutoff(cfg.get("verify_shot_retention_days", 7))
    for f in list_shot_files(shot_root, VERIFY_SUBDIR):
        if f["mtime"] < verify_cut:
            expired.append(f)
            reasons.append(("verify", f["path"]))
    # 4) 只保留最近 N 次运行
    keep_runs = int(cfg.get("keep_recent_runs") or 0)
    if keep_runs > 0:
        runs = _run_dirs(shot_root)
        for r in runs[keep_runs:]:
            for f in r["paths"]:
                expired.append(f)
                reasons.append(("recent_runs", f["path"]))
    # 去重
    uniq = {}
    for f in expired:
        uniq[os.path.abspath(f["path"])] = f
    expired = list(uniq.values())

    archived_zip = ""
    archive_ok = True
    if expired and cfg.get("auto_archive_before_delete", True):
        archived_zip = os.path.join(archive_root, f"自动清理_{now_dt.strftime('%Y%m%d_%H%M%S')}.zip")
        archive_ok = _zip_files(expired, archived_zip, "cache")
        if not archive_ok:
            # 打包失败：不删原文件
            archived_zip = ""
    if archived_zip or not (expired and cfg.get("auto_archive_before_delete", True)):
        # 只有打包成功（或无需打包）才删除
        del_res = _remove_files(expired) if expired else {"deleted_files": 0, "deleted_bytes": 0, "deleted_mb": 0.0}
    else:
        del_res = {"deleted_files": 0, "deleted_bytes": 0, "deleted_mb": 0.0}
    _prune_empty_dirs(shot_root)
    _prune_empty_dirs(log_root)

    # 5) 容量上限
    cap = enforce_capacity(cfg.get("cache_limit_mb", 500), shot_root, log_root)
    total_deleted = del_res["deleted_files"] + int(cap.get("deleted_files", 0))
    total_freed = del_res["deleted_bytes"] + int(cap.get("deleted_bytes", 0))
    line = (f"[自动清理] 时间={now_dt.strftime('%Y-%m-%d %H:%M:%S')} "
            f"删除文件={total_deleted} 释放空间={round(total_freed / (1024 * 1024), 2)}MB "
            f"过期删除={del_res['deleted_files']} 归档={archived_zip or '无'} "
            f"容量触发={'是' if cap.get('triggered') else '否'} "
            f"当前容量={cap.get('after_mb', del_res.get('deleted_mb', 0))}MB/{cfg.get('cache_limit_mb', 500)}MB")
    try:
        lp = auto_clean_log_path(now_dt.strftime("%Y-%m-%d"), log_root)
        with open(lp, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass
    return {
        "time": now_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "deleted_files": total_deleted,
        "deleted_bytes": total_freed,
        "deleted_mb": round(total_freed / (1024 * 1024), 2),
        "expired_deleted": del_res["deleted_files"],
        "archive_zip": archived_zip,
        "archive_ok": archive_ok,
        "capacity": cap,
        "line": line,
    }


def open_cache_dir(shot_root: str = None):
    root = shot_root or CACHE_ROOT
    _ensure_dir(root)
    try:
        os.startfile(root)  # noqa
    except Exception:
        pass
    return root