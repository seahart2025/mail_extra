# -*- coding: utf-8 -*-
"""
scheduler.py —— 工作日定时执行

规则（界面可配）：
1. 每隔 N 小时跑一次，默认 1 小时；
2. 仅工作日（周一至周五）运行，周末自动跳过；
3. 可选「启动后立即执行一次」，方便开机就补一轮；
4. 可选「限定运行时段」（如 08:00-20:00），避免半夜自动跑。

设计取舍：
- 不用 sleep(3600) 而是 20 秒心跳：改配置、暂停、关窗口都能立刻响应，不会留僵尸线程；
- 不用 Windows 计划任务：不需要管理员权限，程序自己就能管住自己；
- 法定节假日与调休没法离线判断，界面上如实说明「节假日请手动暂停」。
"""
from __future__ import annotations

import threading
from datetime import datetime, time, timedelta
from typing import Callable

WEEKDAY_CN = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


def is_workday(moment: datetime) -> bool:
    """周一到周五算工作日；周六周日跳过。"""
    return moment.weekday() < 5


def parse_hhmm(text: str, default: time) -> time:
    """解析「08:00」这类时段，写错就回落到默认值，不让配置把程序搞崩。"""
    try:
        hour, minute = str(text).strip().replace("：", ":").split(":")
        hour, minute = int(hour), int(minute)
        if 0 <= hour <= 23 and 0 <= minute <= 59:
            return time(hour, minute)
    except Exception:
        pass
    return default


class WorkdayScheduler:
    """后台定时器：到点就回调 on_due()，其余判断都在这里做掉。"""

    HEARTBEAT = 20.0          # 心跳间隔（秒）：既是响应速度，也是最小时间精度

    def __init__(self,
                 settings: dict | None = None,
                 on_due: Callable[[], None] | None = None,
                 logger=None,
                 can_run: Callable[[], bool] | None = None,
                 clock: Callable[[], datetime] = datetime.now):
        self._settings = dict(settings or {})
        self._on_due = on_due or (lambda: None)
        self._can_run = can_run or (lambda: True)
        self._log = logger
        self._clock = clock
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._last_run: datetime | None = None
        self._started_at = self._clock()
        self._fired_on_start = False

    # ------------------------------------------------------------ 配置
    def update(self, settings: dict) -> None:
        """热更新配置：改了间隔/开关立即生效，计时从此刻重新起算。"""
        old_enabled = self.enabled
        self._settings = dict(settings or {})
        self._started_at = self._clock()
        self._last_run = None
        self._fired_on_start = False
        if self.enabled and not old_enabled and self._thread and self._thread.is_alive():
            self._say("定时采集已启用")
        elif old_enabled and not self.enabled:
            self._say("定时采集已停用")

    @property
    def enabled(self) -> bool:
        return bool(self._settings.get("enabled"))

    @property
    def interval_hours(self) -> int:
        try:
            return max(1, min(24, int(self._settings.get("interval_hours") or 1)))
        except Exception:
            return 1

    @property
    def workday_only(self) -> bool:
        return bool(self._settings.get("workday_only", True))

    @property
    def run_on_start(self) -> bool:
        return bool(self._settings.get("run_on_start", False))

    @property
    def quiet_enabled(self) -> bool:
        return bool(self._settings.get("quiet_hours_enabled", False))

    def _window(self) -> tuple[time, time]:
        start = parse_hhmm(self._settings.get("quiet_start") or "08:00", time(8, 0))
        end = parse_hhmm(self._settings.get("quiet_end") or "20:00", time(20, 0))
        if end <= start:                      # 写反了就当成 08:00-20:00，别让定时器空转
            return time(8, 0), time(20, 0)
        return start, end

    @property
    def last_run(self) -> datetime | None:
        return self._last_run

    # ------------------------------------------------------------ 线程
    def start(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, name="Scheduler", daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop.set()
        thread = self._thread
        if thread and thread.is_alive():
            thread.join(timeout=3)
        self._thread = None

    def _loop(self) -> None:
        while not self._stop.wait(self.HEARTBEAT):
            try:
                self._tick()
            except Exception as exc:      # 定时器自身不能把程序带崩
                self._say(f"定时器异常（已忽略，下轮继续）：{exc}", level="error")

    # ------------------------------------------------------------ 到点判断
    def _due_time(self, now: datetime) -> datetime | None:
        """本轮应当执行的时刻；配置里的起点以「启用时刻」或「上次执行」为准。"""
        if self.run_on_start and not self._fired_on_start:
            return self._started_at
        base = self._last_run or self._started_at
        return base + timedelta(hours=self.interval_hours)

    def _next_allowed(self, moment: datetime) -> datetime:
        """把时刻往后推到最近一个允许运行的点（跳过周末、时段外）。"""
        current = moment.replace(microsecond=0)
        for _ in range(24 * 60):              # 最多往前找 60 天，防死循环
            if self.quiet_enabled:
                start, end = self._window()
                if current.time() < start:
                    current = current.replace(hour=start.hour, minute=start.minute, second=0)
                elif current.time() >= end:
                    current = (current + timedelta(days=1)).replace(
                        hour=start.hour, minute=start.minute, second=0)
                    continue
            if self.workday_only and not is_workday(current):
                nxt = current + timedelta(days=1)
                if self.quiet_enabled:
                    start, _ = self._window()
                    nxt = nxt.replace(hour=start.hour, minute=start.minute, second=0)
                current = nxt
                continue
            return current
        return current

    def preview(self, now: datetime | None = None) -> datetime | None:
        """界面显示用：下一次预计运行的时刻；未启用返回 None。

        以「计划时刻」为基准往后推，而不是以「此刻」为基准：
        这样周六 15:00 看到的会是「周一 11:00」，与实际触发时刻完全一致，
        不会出现「提示 15:00、实际 11:00 就跑了」的错位。
        """
        if not self.enabled:
            return None
        now = now or self._clock()
        due = self._due_time(now)
        if due is None:
            return None
        return self._next_allowed(due)

    def _tick(self) -> None:
        if not self.enabled:
            return
        now = self._clock()
        # 此刻本身不允许（周末、时段外）就安静等着，不刷日志
        if self._next_allowed(now) > now:
            return
        due = self._due_time(now)
        if due is None:
            return
        if self._next_allowed(due) > now:
            return                            # 还没到计划时刻
        if not self._can_run():
            self._last_run = now              # 避免上一轮没跑完就排队堆积
            self._say("定时任务已到点，但上一轮仍在执行，本轮跳过")
            return
        self._last_run = now
        self._fired_on_start = True
        self._say(f"定时触发采集（间隔 {self.interval_hours} 小时"
                  f"{'，仅工作日' if self.workday_only else ''}）")
        try:
            self._on_due()
        except Exception as exc:
            self._say(f"定时任务启动失败：{exc}", level="error")

    # ------------------------------------------------------------ 日志
    def _say(self, text: str, level: str = "info") -> None:
        if not self._log:
            return
        getattr(self._log, level, self._log.info)(text)

    # ------------------------------------------------------------ 展示
    def describe_next(self, now: datetime | None = None) -> str:
        """把「下次运行」说人话：明天 09:00 / 12月15日（周一）09:00。"""
        if not self.enabled:
            return "定时采集未启用"
        now = now or self._clock()
        nxt = self.preview(now)
        if nxt is None:
            return "下次运行：—"
        days = (nxt.date() - now.date()).days
        head = {0: "今天", 1: "明天", 2: "后天"}.get(days)
        stamp = nxt.strftime("%H:%M")
        if head:
            return f"下次运行：{head} {stamp}（{WEEKDAY_CN[nxt.weekday()]}）"
        return f"下次运行：{nxt.month}月{nxt.day}日 {stamp}（{WEEKDAY_CN[nxt.weekday()]}）"

    def describe_last(self) -> str:
        if not self._last_run:
            return "上次运行：本次启动后尚未执行"
        return f"上次运行：{self._last_run.strftime('%m-%d %H:%M')}"
