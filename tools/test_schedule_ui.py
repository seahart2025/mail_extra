# -*- coding: utf-8 -*-
"""
test_schedule_ui.py —— 定时执行的界面链路验证

用桩替换采集服务，把时间「拨到已到点」，确认：
  1. 定时器回调能正确切回主线程启动采集；
  2. 自动执行不弹任何对话框（人不在电脑前，弹窗只会挡住界面）；
  3. 结果照常写日志、刷新统计卡。

不连邮箱、不写真清单，纯界面链路自检。
"""
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE))

import gui  # noqa: E402
from collector_service import RunSummary  # noqa: E402

POPUPS: list[tuple] = []


class FakeBox:
    """记录所有弹窗调用；一个都不该出现。"""

    def __getattr__(self, name):
        def record(*args, **kwargs):
            POPUPS.append((name, args[:2]))
            return True            # askyesno 之类默认给「是」，避免阻塞
        return record


class FakeService:
    """替代 CollectorService：立刻返回一份假结果。"""

    def __init__(self, cfg, logger, stop_event=None):
        self.cfg = cfg
        self.log = logger

    def run(self, progress=None):
        if progress:
            progress("（桩）正在采集…")
        time.sleep(0.2)
        return RunSummary(mail_scanned=7, mail_matched=3, new_attachments=2,
                          parsed_ok=2, row_cnt=12, bad_cnt=0, sql_inserted=0,
                          elapsed=0.3, status="ok", excel_path="D:/tmp/桩清单.xlsx")


gui.messagebox = FakeBox()
gui.CollectorService = FakeService

FAILS: list[str] = []


def check(cond: bool, label: str) -> None:
    print(("  [通过] " if cond else "  [失败] ") + label)
    if not cond:
        FAILS.append(label)


def pump(app, seconds: float) -> None:
    """手动泵事件循环，让 after() 回调有机会执行。"""
    end = time.time() + seconds
    while time.time() < end:
        app.update()
        time.sleep(0.02)


def main() -> int:
    app = gui.MainWindow()
    app.update()

    try:
        # 制造「本该在一小时前执行」的局面，绕开周末限制以便随时可测
        app.scheduler.update({"enabled": True, "interval_hours": 1,
                              "workday_only": False, "run_on_start": False})
        app.scheduler._last_run = datetime.now() - timedelta(hours=2)

        print("\n场景：到点触发（工作日限制暂时关闭，便于任意时刻验证）")
        before = len(POPUPS)
        app.scheduler._tick()
        pump(app, 2.5)

        logs = app.log_text.get("1.0", "end")
        check("定时触发采集" in logs, "日志记录了「定时触发采集」")
        check("定时采集结束" in logs, "日志记录了一轮结束的统计")
        check(app.stat_labels["row"].cget("text") == "12",
              f"统计卡应刷新为 12 行（实际 {app.stat_labels['row'].cget('text')}）")
        check(len(POPUPS) == before, f"自动执行全程不弹窗（实际弹了 {len(POPUPS) - before} 次）")
        check(not (app.worker and app.worker.is_alive()), "任务已收尾，线程退出")

        print("\n场景：再次到点前不重复执行")
        before2 = len(POPUPS)
        app.scheduler._tick()
        pump(app, 0.8)
        check(app.stat_labels["row"].cget("text") == "12", "未到点不重复跑，数值保持不变")

        print("\n场景：未启用时不跑")
        app.scheduler.update({"enabled": False, "interval_hours": 1})
        app.scheduler._tick()
        pump(app, 0.6)
        check(app.scheduler.preview() is None, "停用后不再计算下次运行时间")
        check(len(POPUPS) == before2, "停用后没有任何弹窗")

        print("\n场景：手动点「立即执行一次」仍然弹窗（有人在电脑前）")
        before3 = len(POPUPS)
        app._start_collect(scheduled=False)
        pump(app, 2.0)
        check(len(POPUPS) > before3, "手动执行照常弹结果框，交互不变")

    finally:
        try:
            app.scheduler.stop()
        except Exception:
            pass
        app.destroy()

    print("\n===== 结论 =====")
    if FAILS:
        print(f"共 {len(FAILS)} 项未通过：" + "；".join(FAILS))
        return 1
    print("全部通过：定时链路通、自动执行静默、手动执行保持交互。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
