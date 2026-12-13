# -*- coding: utf-8 -*-
"""
logger_setup.py —— 运行日志

三个去向：
1. 界面日志区（通过 queue 中转，主线程安全刷新）；
2. 日志文件 logs/run_YYYY-MM-DD.log，每天零点自动换代，保留 60 天；
3. 归档：把 logs 目录下所有日志打包成 zip 放到 logs/archive，便于交接与留存。

日志格式：2026-12-13 17:05:01 [INFO ] 内容
"""
from __future__ import annotations

import logging
import queue
import shutil
import time
from datetime import datetime
from logging.handlers import TimedRotatingFileHandler
from pathlib import Path

LOGGER_NAME = "MailCollector"


class QueueLogHandler(logging.Handler):
    """把日志记录塞进队列，由界面定时取出显示（避免跨线程操作 Tk 控件）。"""

    def __init__(self, log_queue: "queue.Queue[str]"):
        super().__init__()
        self.log_queue = log_queue
        self.setFormatter(logging.Formatter("%(asctime)s [%(levelname)-5s] %(message)s", "%H:%M:%S"))

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self.log_queue.put_nowait(self.format(record))
        except Exception:
            pass


class CollectorLogger:
    """对 logging 的薄封装，负责初始化、写日志、归档日志。"""

    def __init__(self, log_dir: str | Path):
        self.log_dir = Path(log_dir)
        self.log_dir.mkdir(parents=True, exist_ok=True)
        (self.log_dir / "archive").mkdir(parents=True, exist_ok=True)
        self.log_queue: "queue.Queue[str]" = queue.Queue()
        self.logger = logging.getLogger(LOGGER_NAME)
        self.logger.setLevel(logging.INFO)
        self.logger.propagate = False
        self._file_handler: TimedRotatingFileHandler | None = None
        self._attach_handlers()

    # ---------------------------------------------------------------- 初始化
    def _attach_handlers(self) -> None:
        for handler in list(self.logger.handlers):
            self.logger.removeHandler(handler)
            try:
                handler.close()
            except Exception:
                pass

        file_handler = TimedRotatingFileHandler(
            filename=str(self.log_dir / "run.log"),
            when="midnight",
            interval=1,
            backupCount=60,
            encoding="utf-8",
            delay=True,
        )
        file_handler.suffix = "%Y-%m-%d"
        file_handler.setFormatter(
            logging.Formatter("%(asctime)s [%(levelname)-5s] [%(threadName)s] %(message)s",
                              "%Y-%m-%d %H:%M:%S")
        )
        self._file_handler = file_handler
        self.logger.addHandler(file_handler)

        queue_handler = QueueLogHandler(self.log_queue)
        self.logger.addHandler(queue_handler)

    # ---------------------------------------------------------------- 写日志
    def info(self, msg: str) -> None:
        self.logger.info(msg)

    def ok(self, msg: str) -> None:
        """成功类信息，界面上显示为绿色。"""
        self.logger.info("[成功] " + msg)

    def warning(self, msg: str) -> None:
        self.logger.warning(msg)

    def error(self, msg: str) -> None:
        self.logger.error(msg)

    def exception(self, msg: str) -> None:
        self.logger.exception(msg)

    def stage(self, msg: str) -> None:
        """阶段标题，便于在长日志里定位。"""
        self.logger.info("=" * 10 + " " + msg + " " + "=" * 10)

    # ---------------------------------------------------------------- 归档
    def archive(self) -> Path | None:
        """把当前日志目录打包为 zip，返回压缩包路径；没有日志时返回 None。

        打包后当前 run.log 继续沿用（不清空），归档只是留一份快照。
        """
        log_files = [p for p in self.log_dir.glob("*.log*") if p.is_file()]
        if not log_files:
            return None
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        target = self.log_dir / "archive" / f"运行日志归档_{stamp}"
        # 先复制到临时目录再压缩，保证压缩包只包含日志本身
        tmp_dir = self.log_dir / "archive" / f"_tmp_{stamp}"
        tmp_dir.mkdir(parents=True, exist_ok=True)
        for path in log_files:
            try:
                shutil.copy2(path, tmp_dir / path.name)
            except Exception:
                pass
        archive_path = shutil.make_archive(str(target), "zip", root_dir=str(tmp_dir))
        shutil.rmtree(tmp_dir, ignore_errors=True)
        return Path(archive_path)

    def close(self) -> None:
        for handler in list(self.logger.handlers):
            try:
                handler.flush()
                handler.close()
            except Exception:
                pass
            self.logger.removeHandler(handler)


def human_size(num: int | float) -> str:
    """字节数转人类可读，日志里打附件大小时用。"""
    for unit in ("B", "KB", "MB", "GB"):
        if num < 1024 or unit == "GB":
            return f"{num:.1f}{unit}" if unit != "B" else f"{int(num)}B"
        num /= 1024
    return f"{num:.1f}GB"


def now_text() -> str:
    return time.strftime("%Y-%m-%d %H:%M:%S")
