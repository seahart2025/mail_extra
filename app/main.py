# -*- coding: utf-8 -*-
"""
main.py —— 程序入口

双击运行：python main.py

三件事：
1. 声明 DPI 感知，高分屏下界面不模糊；
2. 单实例锁：已经开着一个，再双击只提示，不重复启动（避免两个进程抢同一批文件）；
3. 未捕获异常兜底：界面回调里崩了也弹提示并写日志，而不是悄悄消失。
"""
from __future__ import annotations

import socket
import sys
import traceback

LOCK_PORT = 47623


def enable_dpi_awareness() -> None:
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            from ctypes import windll
            windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def acquire_single_instance() -> socket.socket | None:
    """用一个本地端口当锁；返回 socket 表示拿到了，返回 None 表示已有实例。"""
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        sock.bind(("127.0.0.1", LOCK_PORT))
        sock.listen(1)
        return sock
    except OSError:
        try:
            sock.close()
        except Exception:
            pass
        return None


def main() -> int:
    enable_dpi_awareness()

    import tkinter as tk
    from tkinter import messagebox

    lock = acquire_single_instance()

    from gui import MainWindow

    app = MainWindow()

    if lock is None:
        app.withdraw()
        messagebox.showinfo("程序已在运行",
                            "「厦门高士达自动邮件信息采集工具」已经打开了一个窗口。\n"
                            "请切换到已运行的窗口，避免两个进程同时处理同一批附件。")
        app.destroy()
        return 0

    def handle_exception(exc_type, exc_value, exc_tb):
        detail = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        try:
            app.logger.error("界面回调异常：" + detail.replace("\n", " | "))
        except Exception:
            pass
        try:
            messagebox.showerror("程序异常", f"发生未处理的异常：\n\n{exc_value}\n\n"
                                              "详细信息已写入运行日志。")
        except Exception:
            pass

    app.report_callback_exception = handle_exception  # type: ignore[method-assign]

    try:
        app.mainloop()
    finally:
        try:
            lock.close()
        except Exception:
            pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
