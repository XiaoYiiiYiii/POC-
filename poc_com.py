# -*- coding: utf-8 -*-
"""POC 助手 - COM 初始化与连接守卫。

背景：比对/回读/录入都在后台线程里跑，而读报表用的是 win32com（WPS/Excel）。
后台线程没有 CoInitialize 时，一律报 `[WinError -2147221008] 尚未调用 CoInitialize`，
调用方如果只当成“读不到”，就会把整表判成“新增”，进而重复建单。

这里统一：每个线程入口 CoInitialize（STA）→ 用完 CoUninitialize；
遇到 CO_E_NOTINITIALIZED 自动重新初始化并重试一次。
"""
import sys

COM_NOT_INIT = -2147221008          # CO_E_NOTINITIALIZED
COM_HAS_NO_INTERFACE = -2147467262  # E_NOINTERFACE，常见于实例被别的位宽占用

try:
    import pythoncom
except Exception:                    # 没装 pywin32 时降级：只做错误识别
    pythoncom = None


def com_available() -> bool:
    return pythoncom is not None


class ComSession:
    """with ComSession(log, tag): ...  线程内 COM 初始化（可嵌套，只有最外层真正 Init）。"""

    def __init__(self, log=None, tag=""):
        self.log = log
        self.tag = tag
        self.handled = False
        self.error = ""

    def __enter__(self):
        if pythoncom is None:
            self.error = "pywin32 不可用"
            return self
        try:
            pythoncom.CoInitialize()
            self.handled = True
            if self.log:
                self.log(f"[COM] 线程 {self.tag or '-'} 初始化成功（STA）")
        except Exception as e:                     # 已初始化等异常按“本层不管”处理
            self.error = f"{type(e).__name__}: {e}"
            if self.log:
                self.log(f"[COM] 线程 {self.tag or '-'} 初始化返回：{self.error}")
        return self

    def __exit__(self, et, ev, tb):
        if self.handled and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        return False


def is_com_error(e) -> bool:
    """是否是 COM 未初始化这类错误（需要重试，而不是判定“读不到”）。"""
    if isinstance(e, BaseException):
        args = getattr(e, "args", ()) or ()
        for a in args:
            if isinstance(a, int) and a == COM_NOT_INIT:
                return True
        text = f"{type(e).__name__}: {e}"
    else:
        text = str(e)
    return ("-2147221008" in text) or ("CoInitialize" in text) or ("尚未调用" in text)


def run_with_com(fn, log=None, tag=""):
    """在已初始化 COM 的上下文里执行 fn()；遇到“尚未调用 CoInitialize”自动重试一次。"""
    with ComSession(log, tag):
        try:
            return fn()
        except Exception as e:
            if is_com_error(e):
                if log:
                    log(f"[COM] {tag or '-'} 首次执行报未初始化，重新初始化后重试一次：{e}")
                try:
                    if pythoncom is not None:
                        pythoncom.CoInitialize()
                except Exception:
                    pass
                return fn()
            raise


def describe(e) -> str:
    """给界面用的人话错误说明：区分 POC 没开 / COM 没初始化。"""
    if is_com_error(e):
        return "COM 初始化失败（尚未调用 CoInitialize），请点『重连 POC』"
    text = f"{type(e).__name__}: {e}"
    if ("主窗口" in text) or ("没有找到" in text) or ("POC" in text and "窗口" in text):
        return "POC 程序未启动或未登录，请先打开 POC 并登录"
    if "timeout" in text.lower() or "超时" in text:
        return "POC 响应超时（可能正在弹窗或被遮挡）"
    return text