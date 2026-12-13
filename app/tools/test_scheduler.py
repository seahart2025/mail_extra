# -*- coding: utf-8 -*-
"""
test_scheduler.py —— 定时器逻辑验证（假时钟，不用真等一小时）

覆盖：整点触发、周末跳过、跨周末推算、限定时段、启动即跑、上一轮占用时跳过。
"""
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from scheduler import WorkdayScheduler, is_workday  # noqa: E402

FAILS: list[str] = []


class Clock:
    """可控时钟：测试想让它几点就几点。"""

    def __init__(self, moment: datetime):
        self.now = moment

    def __call__(self) -> datetime:
        return self.now


class Logger:
    def __init__(self):
        self.lines: list[str] = []

    def info(self, msg): self.lines.append(str(msg))

    def ok(self, msg): self.lines.append(str(msg))

    def warning(self, msg): self.lines.append(str(msg))

    def error(self, msg): self.lines.append(str(msg))

    def text(self) -> str:
        return " ｜ ".join(self.lines)


def check(cond: bool, label: str) -> None:
    print(("  [通过] " if cond else "  [失败] ") + label)
    if not cond:
        FAILS.append(label)


def build(clock: Clock, **settings):
    cfg = {"enabled": True, "interval_hours": 1, "workday_only": True,
           "run_on_start": False, "quiet_hours_enabled": False,
           "quiet_start": "08:00", "quiet_end": "20:00"}
    cfg.update(settings)
    fired: list[datetime] = []
    log = Logger()
    sched = WorkdayScheduler(cfg, on_due=lambda: fired.append(clock.now),
                             logger=log, can_run=lambda: True, clock=clock)
    return sched, fired, log


def main() -> int:
    # 2026-12-16 是周三
    base = datetime(2026, 12, 16, 9, 0, 0)
    print("\n场景 1：工作日每 1 小时 —— 到点才跑")
    clock = Clock(base)
    sched, fired, log = build(clock)
    check(sched.preview() == datetime(2026, 12, 16, 10, 0),
          f"下次运行应为 10:00（实际 {sched.preview()}）")
    clock.now = datetime(2026, 12, 16, 9, 59, 30)
    sched._tick()
    check(not fired, "09:59 不到点，不执行")
    clock.now = datetime(2026, 12, 16, 10, 0, 5)
    sched._tick()
    check(len(fired) == 1, "10:00 到点执行一次")
    sched._tick()
    check(len(fired) == 1, "紧接着再触发不会重复执行")

    print("\n场景 2：周末不跑")
    clock2 = Clock(datetime(2026, 12, 19, 10, 0))       # 周六
    sched2, fired2, _ = build(clock2)
    clock2.now = datetime(2026, 12, 19, 15, 0)
    sched2._tick()
    check(not fired2, "周六整天不执行")
    check(sched2.preview() == datetime(2026, 12, 21, 11, 0),
          f"应顺延到周一 11:00（实际 {sched2.preview()}）")
    check(is_workday(datetime(2026, 12, 21)) and not is_workday(datetime(2026, 12, 19)),
          "工作日判定：周一 True、周六 False")

    print("\n场景 3：限定时段 08:00-20:00 —— 下班后不跑")
    clock3 = Clock(datetime(2026, 12, 18, 19, 0))       # 周五 19:00
    sched3, fired3, _ = build(clock3, quiet_hours_enabled=True)
    check(sched3.preview() == datetime(2026, 12, 21, 8, 0),
          f"周五 20:00 那轮应推到周一 08:00（实际 {sched3.preview()}）")
    clock3.now = datetime(2026, 12, 18, 20, 0, 30)
    sched3._tick()
    check(not fired3, "20:00 之后不执行")

    print("\n场景 4：启动后立即执行一次")
    clock4 = Clock(datetime(2026, 12, 17, 8, 30))       # 周四
    sched4, fired4, _ = build(clock4, run_on_start=True)
    clock4.now = datetime(2026, 12, 17, 8, 30, 2)
    sched4._tick()
    check(len(fired4) == 1, "勾了「启动即跑」，第一次心跳就执行")

    print("\n场景 5：上一轮还没跑完 —— 跳过不排队")
    clock5 = Clock(base)
    log5 = Logger()
    sched5 = WorkdayScheduler({"enabled": True, "interval_hours": 1},
                              on_due=lambda: None, logger=log5,
                              can_run=lambda: False, clock=clock5)
    clock5.now = datetime(2026, 12, 16, 10, 0, 10)
    sched5._tick()
    check("上一轮仍在执行" in log5.text(), "日志说明本轮被跳过，不会堆积")
    check(sched5.last_run is not None, "已记下时间点，避免每分钟重试")

    print("\n场景 6：参数兜底")
    clock6 = Clock(base)
    sched6, _, _ = build(clock6, interval_hours=99)
    check(sched6.interval_hours == 24, "间隔 99 小时被夹到 24")
    sched7, _, _ = build(clock6, interval_hours=0)
    check(sched7.interval_hours == 1, "间隔 0 被夹到 1（不允许 0，避免死循环）")
    sched8, _, _ = build(clock6, enabled=False)
    check(sched8.preview() is None and "未启用" in sched8.describe_next(),
          "未启用时不给出下次时间")

    print("\n场景 7：中文提示")
    clock9 = Clock(datetime(2026, 12, 16, 9, 30))
    sched9, _, _ = build(clock9)
    check("今天 10:30（周三）" in sched9.describe_next(),
          f"提示应说人话（实际：{sched9.describe_next()}）")
    clock10 = Clock(datetime(2026, 12, 19, 9, 30))     # 周六
    sched10, _, _ = build(clock10)
    hint = sched10.describe_next()
    check("周一" in hint and ("后天" in hint or "12月21日" in hint),
          f"跨周末要说清日期与星期（实际：{hint}）")

    print("\n===== 结论 =====")
    if FAILS:
        print(f"共 {len(FAILS)} 项未通过：" + "；".join(FAILS))
        return 1
    print("全部通过：触发时机、周末跳过、时段限制、占用跳过都符合预期。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
