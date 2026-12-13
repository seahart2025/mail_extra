# -*- coding: utf-8 -*-
"""tools/test_pipeline_mock.py —— 用桩替换 IMAP，端到端验证流水线与幂等。

只验证「采集之后」的全部环节：落盘 → 台账 → 解析 → 合并 → 出清单 → 台账统计。
连跑两遍，第二遍应当一个附件都不新增（幂等）。
"""
from __future__ import annotations

import hashlib
import io
import shutil
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE))

from openpyxl import Workbook, load_workbook                     # noqa: E402

import collector_service as cs                                   # noqa: E402
from config import load_config                                   # noqa: E402
from logger_setup import CollectorLogger                         # noqa: E402
from mail_engine import MailAttachment, MailItem                 # noqa: E402

WORK = BASE / "data" / "_mock"


def build_xlsx(title: str, headers: list[str], rows: list[list]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws["A1"] = title
    for i, h in enumerate(headers, start=1):
        ws.cell(row=3, column=i, value=h)
    for r, row in enumerate(rows, start=4):
        for c, value in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=value)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def make_item(uid: str, mid: str, subject: str, sender: str, email: str,
              date: str, files: list[tuple[str, bytes]]) -> MailItem:
    atts = [MailAttachment(file_name=name, data=data,
                           sha256=hashlib.sha256(data).hexdigest(),
                           ext=Path(name).suffix.lower())
            for name, data in files]
    return MailItem(uid=uid, message_id=mid, subject=subject, sender_name=sender,
                    sender_email=email, date_str=date, attachments=atts)


ITEMS: list[MailItem] = []


class FakeCollector:
    """替身：不做网络连接，直接吐出预置邮件。"""

    def __init__(self, cfg, logger):
        self.log = logger

    def connect(self, stop_check=None) -> None:
        self.log.ok("（桩）模拟登录成功")

    def close(self) -> None:
        pass

    def iter_mails(self, stop_check=None, progress=None, skipped_check=None, stats=None):
        for item in ITEMS:
            if skipped_check and skipped_check(item.message_id):
                if stats:
                    stats.skipped_done += 1
                self.log.info(f"（桩）台账已处理，跳过：{item.subject}")
                continue
            if stats:
                stats.checked += 1
                stats.matched += 1
                stats.attachments += len(item.attachments)
            if progress:
                progress(f"（桩）处理 {item.subject}")
            yield item


def main() -> int:
    if WORK.exists():
        shutil.rmtree(WORK)
    (WORK / "attach").mkdir(parents=True)
    (WORK / "out").mkdir(parents=True)
    (WORK / "logs").mkdir(parents=True)
    (WORK / "dead").mkdir(parents=True)

    ITEMS.extend([
        make_item("1", "<m1@supplier>", "回复：12月提货通知单", "宁波恒力五金", "wang@hl.com",
                  "2026-12-12 10:15:00",
                  [("回函_恒力.xlsx", build_xlsx("提货通知单", ["料号", "品名", "数量", "交期"],
                                              [["WL-1001", "法兰", 120, "2026-12-20"],
                                               ["WL-1002", "螺栓", 3000, "2026-12-18"]]))]),
        make_item("2", "<m2@supplier>", "回复：交期确认", "中达机械", "li@zd.com",
                  "2026-12-12 14:40:00",
                  [("回函_中达.xlsx", build_xlsx("交期确认", ["物料编码", "品名", "数量", "交货日期"],
                                              [["PC-2001", "轴承", 200, "2026-12-22"]])),
                   ("回函_中达_副本.xlsx", build_xlsx("交期确认", ["物料编码", "品名", "数量", "交货日期"],
                                                 [["PC-2001", "轴承", 200, "2026-12-22"]]))]),
        # 第三封只带一张电子发票（PDF）：只归档、进「发票附件」表，不做表格解析
        make_item("3", "<m3@supplier>", "12月发票", "宁波恒力五金", "wang@hl.com",
                  "2026-12-12 16:05:00",
                  [("发票_恒力_202612.pdf", b"%PDF-1.4\nfake invoice for test\n%%EOF")]),
    ])

    cfg = load_config()
    cfg["paths"].update({
        "attach_dir": str(WORK / "attach"),
        "out_dir": str(WORK / "out"),
        "log_dir": str(WORK / "logs"),
        "dead_dir": str(WORK / "dead"),
        "ledger_path": str(WORK / "ledger.db"),
    })
    cfg["parse"].update({"mode": "auto", "header_row": 1, "data_start_row": 2,
                         "col_start": "A", "col_end": "", "sheet_index": 1})
    cfg["parse"]["column_map"] = "料号 = 物料编码\n交期 = 交货日期"
    logger = CollectorLogger(WORK / "logs")
    cs.ImapCollector = FakeCollector  # type: ignore[assignment]

    ok = True

    def check(cond: bool, text: str) -> None:
        nonlocal ok
        print(("  [通过] " if cond else "  [失败] ") + text)
        if not cond:
            ok = False

    print("===== 第一轮 =====")
    first = cs.CollectorService(cfg, logger).run()
    print(f"  邮件 {first.mail_scanned} / 新附件 {first.new_attachments} / "
          f"发票 {first.invoice_cnt} / 行数 {first.row_cnt} / 异常 {first.bad_cnt}")
    check(first.mail_scanned == 3, "应扫描 3 封邮件")
    # 第二封邮件带了两个内容完全相同的附件，按 SHA256 去重后只应归档 2 个；第三封是发票
    check(first.new_attachments == 3, "内容重复的附件应去重（4 个附件 → 归档 3 个）")
    check(first.invoice_cnt == 1, "应识别出 1 个发票附件")
    check(first.row_cnt == 3, "应合并 3 行数据")
    check(Path(first.excel_path).exists(), "清单应生成")
    check(len(list((WORK / "attach").rglob("*.xlsx"))) == 2, "归档目录应有 2 个唯一表格文件")
    check((WORK / "attach" / "发票").exists(), "发票应单独归档到 attach/发票 目录")
    wb = load_workbook(first.excel_path)
    check("发票附件" in wb.sheetnames, "清单应有「发票附件」工作表")
    check("发票数" in [c.value for c in wb["按供应商汇总"][1]], "汇总表应有「发票数」列")
    wb.close()

    print("\n===== 第二轮（幂等） =====")
    second = cs.CollectorService(cfg, logger).run()
    print(f"  邮件 {second.mail_scanned} / 新附件 {second.new_attachments} / 行数 {second.row_cnt}")
    check(second.new_attachments == 0, "重复运行不应新增附件")
    check(second.row_cnt == 0, "重复运行不应产生新行")
    check(len(list((WORK / "attach").rglob("*.xlsx"))) == 2, "归档文件数不应变化")

    # 校验清单内容
    wb = load_workbook(first.excel_path)
    check(wb.sheetnames == ["明细", "发票附件", "按供应商汇总", "异常待核", "运行日志"],
          "应有五张工作表（含发票附件）")
    detail = wb["明细"]
    check(detail.max_row == 4, "明细应为表头 + 3 行")
    first_row = [c.value for c in detail[2]]
    check(first_row[0] == "宁波恒力五金", "供应商列应取发件人显示名")
    check("WL-1001" in [str(v) for v in first_row], "料号应出现在明细中")

    print("\n结论：" + ("全部通过 ✔" if ok else "存在失败项 ✘"))
    print(f"产物：{WORK}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
