# -*- coding: utf-8 -*-
"""日志管理：打开/定位、按日期归档清理、自动清理过期日志、失败截图、本次错误导出 zip。

目录约定（统一放到 _poc_data/logs，和日志同目录）：
  - 运行日志_YYYYMMDD.txt        每日运行日志（界面日志区同步写入）
  - 操作日志_YYYYMMDD.csv        一键/操作汇总日志（enh.OperationLog）
  - adjust_error.log             补平/录入失败事件明细（含批号、原因、截图文件名）
  - 失败截图_YYYYMMDD_HHMMSS_批号_原因.png  每次失败自动截取的 POC 屏幕
  - archive/YYYYMMDD/...         清理前按日期归档的旧日志
"""
from __future__ import annotations

import os
import re
import shutil
import time
import zipfile
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
try:
    import poc_enhance as enh
    LOG_DIR = enh.LOG_DIR
except Exception:
    LOG_DIR = os.path.join(HERE, "_poc_data", "logs")
ARCHIVE_DIRNAME = "archive"


def ensure_log_dir(log_dir: str = "") -> str:
    d = log_dir or LOG_DIR
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        pass
    return d


def current_log_path(day: str = None, log_dir: str = "") -> str:
    d = ensure_log_dir(log_dir)
    day = day or datetime.now().strftime("%Y%m%d")
    return os.path.join(d, f"运行日志_{day}.txt")


def error_log_path(log_dir: str = "") -> str:
    return os.path.join(ensure_log_dir(log_dir), "adjust_error.log")


def _safe_name(s: str, maxlen: int = 42) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(s or ""))
    s = re.sub(r"\s+", "_", s).strip("._")
    return s[:maxlen] or "未知"


# ---------------------------------------------------------------- 打开 / 定位
def open_log_file(path: str, locate: bool = True) -> bool:
    """用系统默认程序打开当前日志，并在资源管理器中定位到该文件。"""
    path = os.path.abspath(path)
    d = os.path.dirname(path)
    os.makedirs(d, exist_ok=True)
    if not os.path.exists(path):
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write(f"日志文件创建于 {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        except Exception:
            pass
    opened = False
    try:
        if os.name == "nt":
            os.startfile(path)
            opened = True
        else:
            import subprocess
            subprocess.Popen(["xdg-open", path])
            opened = True
    except Exception:
        pass
    if locate:
        try:
            if os.name == "nt":
                import subprocess
                subprocess.Popen(["explorer", "/select,", path])
            else:
                import subprocess
                subprocess.Popen(["xdg-open", d])
        except Exception:
            pass
    return opened


# ---------------------------------------------------------------- 归档 / 清理
_DATE_RE = re.compile(r"(20\d{6})")


def _file_date_str(path: str) -> str:
    name = os.path.basename(path)
    m = _DATE_RE.search(name)
    if m:
        return m.group(1)
    try:
        return datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y%m%d")
    except Exception:
        return datetime.now().strftime("%Y%m%d")


def _is_log_file(name: str) -> bool:
    n = name
    if n.endswith(".tmp") or n.endswith(".bak"):
        return False
    return (n.startswith("运行日志_") and n.endswith(".txt")) or \
           (n.startswith("操作日志_") and n.endswith(".csv")) or \
           n == "adjust_error.log" or \
           (n.startswith("失败截图_") and n.endswith(".png"))


def archive_and_clear(log_dir: str = "", clear_current: bool = True) -> dict:
    """清理日志：先把现有日志按日期移动到 archive/YYYYMMDD/ ，再清空今天的运行日志。
    返回 {"moved": n, "archive": 归档目录, "cleared": 当前日志路径}。"""
    d = ensure_log_dir(log_dir)
    arch = os.path.join(d, ARCHIVE_DIRNAME)
    os.makedirs(arch, exist_ok=True)
    moved = 0
    try:
        names = os.listdir(d)
    except Exception:
        names = []
    for n in names:
        src = os.path.join(d, n)
        if not os.path.isfile(src) or not _is_log_file(n):
            continue
        day = _file_date_str(src)
        sub = os.path.join(arch, day)
        try:
            os.makedirs(sub, exist_ok=True)
            dst = os.path.join(sub, n)
            if os.path.exists(dst):
                stem, ext = os.path.splitext(n)
                dst = os.path.join(sub, f"{stem}_{datetime.now().strftime('%H%M%S')}{ext}")
            shutil.move(src, dst)
            moved += 1
        except Exception:
            # 文件被占用（例如日志正被打开）时跳过，不阻塞清理
            continue
    cur = current_log_path(log_dir=d)
    cleared = ""
    if clear_current:
        try:
            with open(cur, "w", encoding="utf-8") as f:
                f.write(f"日志已于 {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} 清理"
                        f"（旧日志已归档到 archive 子目录）\n")
            cleared = cur
        except Exception:
            pass
    return {"moved": moved, "archive": arch, "cleared": cleared}


def cleanup_old_logs(days: int = 30, log_dir: str = "") -> dict:
    """自动清理超过 N 天的日志：删除 archive 中超过 N 天的归档目录/文件，
    以及日志目录里超过 N 天的历史日志文件（不动今天的日志）。返回 {"removed": n, "names": [...]}。"""
    try:
        days = max(1, int(days))
    except Exception:
        days = 30
    cutoff = time.time() - days * 86400
    d = ensure_log_dir(log_dir)
    arch = os.path.join(d, ARCHIVE_DIRNAME)
    removed, names = 0, []

    def _old(path):
        try:
            return os.path.getmtime(path) < cutoff
        except Exception:
            return False

    # 1) archive/YYYYMMDD 归档目录：按目录日期判断（无日期用 mtime）
    if os.path.isdir(arch):
        for n in list(os.listdir(arch)):
            p = os.path.join(arch, n)
            old = False
            m = _DATE_RE.fullmatch(n)
            if m:
                try:
                    dt = datetime.strptime(n, "%Y%m%d")
                    old = dt.timestamp() < cutoff
                except Exception:
                    old = _old(p)
            else:
                old = _old(p)
            if not old:
                # 目录里文件也逐个判旧
                if os.path.isdir(p):
                    for fn in list(os.listdir(p)):
                        fp = os.path.join(p, fn)
                        if os.path.isfile(fp) and _old(fp):
                            try:
                                os.remove(fp)
                                removed += 1
                                names.append(os.path.join(n, fn))
                            except Exception:
                                pass
                continue
            try:
                if os.path.isdir(p):
                    for fn in list(os.listdir(p)):
                        names.append(os.path.join(n, fn))
                    shutil.rmtree(p, ignore_errors=True)
                else:
                    os.remove(p)
                removed += 1
                names.append(n)
            except Exception:
                pass
    # 2) 日志目录里的历史日志（按文件名日期/mtime 超过 N 天；今天的不删）
    today = datetime.now().strftime("%Y%m%d")
    try:
        entries = os.listdir(d)
    except Exception:
        entries = []
    for n in entries:
        p = os.path.join(d, n)
        if not os.path.isfile(p) or not _is_log_file(n):
            continue
        day = _file_date_str(p)
        if day >= today:
            continue
        old = _old(p)
        if not old and _DATE_RE.search(n):
            try:
                dt = datetime.strptime(day, "%Y%m%d")
                old = dt.timestamp() < cutoff
            except Exception:
                old = False
        if old:
            try:
                os.remove(p)
                removed += 1
                names.append(n)
            except Exception:
                pass
    return {"removed": removed, "names": names}


# ---------------------------------------------------------------- 失败截图
def capture_failure_shot(batch: str, reason: str, log_dir: str = "", poc_hwnd=None,
                         prefix: str = "失败截图") -> str:
    """每次失败自动截取当前 POC 屏幕（取不到 POC 窗口矩形则截全屏），
    文件名含 时间_批号_失败原因，存到日志同目录。返回截图绝对路径，失败返回 ""。"""
    d = ensure_log_dir(log_dir)
    now = datetime.now()
    stamp = now.strftime("%Y%m%d_%H%M%S")
    name = f"{prefix}_{stamp}_{_safe_name(batch)}_{_safe_name(reason)}.png"
    path = os.path.join(d, name)
    img = None
    try:
        from PIL import ImageGrab
        bbox = None
        if poc_hwnd:
            try:
                import win32gui
                if win32gui.IsWindow(int(poc_hwnd)) and not win32gui.IsIconic(int(poc_hwnd)):
                    l, t, r, b = win32gui.GetWindowRect(int(poc_hwnd))
                    if r - l > 50 and b - t > 50:
                        bbox = (max(0, l), max(0, t), r, b)
            except Exception:
                bbox = None
        if bbox:
            try:
                img = ImageGrab.grab(bbox=bbox, all_screens=True)
            except Exception:
                img = ImageGrab.grab(bbox=bbox)
        else:
            img = ImageGrab.grab(all_screens=True)
    except Exception:
        try:
            from PIL import ImageGrab
            img = ImageGrab.grab()
        except Exception:
            img = None
    if img is None:
        return ""
    try:
        img.save(path)
    except Exception:
        # 文件名过长等极端情况，缩短原因段重试
        alt = os.path.join(d, f"{prefix}_{stamp}_{_safe_name(batch, 20)}_{_safe_name(reason, 16)}.png")
        try:
            img.save(alt)
            path = alt
        except Exception:
            return ""
    return path


def append_error_event(text: str, log_dir: str = "") -> bool:
    try:
        p = error_log_path(log_dir)
        ensure_log_dir(log_dir)
        with open(p, "a", encoding="utf-8") as f:
            f.write(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} {text}\n")
        return True
    except Exception:
        return False


# ---------------------------------------------------------------- 导出本次错误
def export_error_zip(out_dir: str, run_lines: list, shot_paths: list,
                     extra_note: str = "", log_dir: str = "") -> str:
    """把本次运行日志片段 + 失败截屏打包为一个 zip（文件名带日期时间），返回 zip 路径。"""
    out_dir = out_dir or os.path.join(HERE, "_poc_data", "error_exports")
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    zpath = os.path.join(out_dir, f"本次错误_{stamp}.zip")
    lines = list(run_lines or [])
    if not lines:
        try:
            p = current_log_path(log_dir=log_dir)
            if os.path.exists(p):
                with open(p, "r", encoding="utf-8", errors="replace") as f:
                    lines = f.readlines()[-300:]
        except Exception:
            lines = []
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        body = "".join(lines)
        if extra_note:
            body += "\n\n===== 备注 =====\n" + extra_note + "\n"
        if not body.strip():
            body = f"（{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}）本次运行暂无日志记录。\n"
        z.writestr("本次运行日志片段.txt", body.encode("utf-8"))
        added = set()
        for sp in shot_paths or []:
            try:
                sp = str(sp or "")
                if not sp or sp in added or not os.path.isfile(sp):
                    continue
                added.add(sp)
                z.write(sp, arcname=os.path.join("失败截图", os.path.basename(sp)))
            except Exception:
                continue
        # 附带最近的 adjust_error.log 明细（若有）
        try:
            ep = error_log_path(log_dir)
            if os.path.isfile(ep):
                with open(ep, "r", encoding="utf-8", errors="replace") as f:
                    tail = f.readlines()[-500:]
                if tail:
                    z.writestr("adjust_error_最近.txt", "".join(tail).encode("utf-8"))
        except Exception:
            pass
    return zpath