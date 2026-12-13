# -*- coding: utf-8 -*-
"""
run_once.py —— 命令行跑一轮真实采集（不打开界面，便于排查与定时任务）

用法：
    python tools/run_once.py            正常跑一轮
    python tools/run_once.py --rebuild  不连邮箱，直接拿归档目录里已有的附件重建清单
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from collector_service import CollectorService  # noqa: E402
from config import load_config  # noqa: E402
from logger_setup import CollectorLogger  # noqa: E402


def main() -> int:
    cfg = load_config()
    logger = CollectorLogger(cfg["paths"]["log_dir"])
    service = CollectorService(cfg, logger)

    if "--rebuild" in sys.argv:
        summary = service.rebuild_from_archive()
    else:
        summary = service.run(progress=lambda text: print(f"  … {text}"))

    print("\n===== 本轮结果 =====")
    print(f"状态      : {summary.status}")
    print(f"扫描邮件  : {summary.mail_scanned} 封，命中 {summary.mail_matched} 封")
    print(f"新归档附件: {summary.new_attachments} 个（解析成功 {summary.parsed_ok} 个）")
    print(f"合并记录  : {summary.row_cnt} 行")
    print(f"异常附件  : {summary.bad_cnt} 个")
    print(f"写入 SQL  : {summary.sql_inserted} 行")
    print(f"耗时      : {summary.elapsed:.1f} 秒")
    if summary.excel_path:
        print(f"清单文件  : {summary.excel_path}")
    if summary.message:
        print(f"备注      : {summary.message}")
    logger.close()
    return 0 if summary.status in ("ok", "partial") else 1


if __name__ == "__main__":
    sys.exit(main())
