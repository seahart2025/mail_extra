# -*- coding: utf-8 -*-
"""
test_offline.py —— 离线自测（不连邮箱、不发邮件）

做法：造 4 份风格不同的仿真附件，把「解析 → 归档 → 合并 → 出清单」整条链路跑一遍，
验证行号列号配置、表头探测、日期序列号、异常隔离都按预期工作。

运行：python test_offline.py
产物：data/_selftest/ 下（可随时删除，不影响正式数据）
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

from collector_service import save_attachment                      # noqa: E402
from config import load_config                                      # noqa: E402
from excel_reader import ExcelParseError, parse_workbook            # noqa: E402
from logger_setup import CollectorLogger                            # noqa: E402
from report_writer import write_report                              # noqa: E402

WORK = BASE / "data" / "_selftest"
ATTACH = WORK / "attach"
OUT = WORK / "out"
LOGS = WORK / "logs"


def make_standard(path: Path) -> None:
    """典型模板：第 1 行大标题、第 2 行说明、第 3 行表头、第 4 行起数据。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "提货通知单"
    ws["A1"] = "杭州鹏城科技  提货通知单"
    ws["A1"].font = Font(size=16, bold=True)
    ws.merge_cells("A1:D1")
    ws["A2"] = "供应商：宁波恒力五金有限公司    回函日期：2026-12-12"
    ws.merge_cells("A2:D2")
    headers = ["料号", "品名", "数量", "交期"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=3, column=i, value=h)
    data = [
        ("WL-1001", "不锈钢法兰", 120, "2026-12-20"),
        ("WL-1002", "六角螺栓 M8", 3000, "2026-12-18"),
        ("WL-1003", "密封垫片", 500, "2026-12-25"),
    ]
    for r, row in enumerate(data, start=4):
        for c, value in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=value)
    wb.save(path)


def make_header_on_row1(path: Path) -> None:
    """表头就在第 1 行，列数多两列，结束列留空时应能取到 F。"""
    wb = Workbook()
    ws = wb.active
    ws.append(["物料编码", "物料名称", "规格型号", "订购数量", "交货日期", "备注"])
    ws.append(["PC-2001", "轴承 6205", "Φ25×52", 200, "2026-12-22", "加急"])
    ws.append(["PC-2002", "链条 08B", "1.5 米", 30, "2026-12-28", ""])
    wb.save(path)


def make_serial_date(path: Path) -> None:
    """交期是 Excel 序列号（文本形式），应被转成日期。"""
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "回函明细"
    ws.merge_cells("A1:D1")
    ws["A2"] = "料号"
    ws["B2"] = "品名"
    ws["C2"] = "数量"
    ws["D2"] = "交期"
    rows = [("GD-3001", "液压油管", 80, "46376"),
            ("GD-3002", "快接头", 150, "46380")]
    for r, row in enumerate(rows, start=3):
        for c, value in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=value)
    wb.save(path)


def make_broken(path: Path) -> None:
    """坏模板：只有标题、没有表头关键词，用来验证「异常隔离」。"""
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "本月无交货"
    ws["A3"] = "谢谢"
    wb.save(path)


def main() -> int:
    if WORK.exists():
        shutil.rmtree(WORK)
    for folder in (ATTACH, OUT, LOGS):
        folder.mkdir(parents=True, exist_ok=True)

    logger = CollectorLogger(LOGS)
    cfg = load_config()
    rule = dict(cfg["parse"])
    # 自测自带固定参数，不受界面上调过的行号列号影响，否则一改配置自测就「假失败」
    rule.update({"mode": "auto", "header_row": 1, "data_start_row": 2,
                 "col_start": "A", "col_end": "", "sheet_index": 1})
    rule["column_map"] = "料号 = 物料编码, 物料号\n交期 = 交货日期, 到货日期"
    logger.stage("离线自测开始")

    # ---- 造附件 ----
    samples = {
        "提货通知单_恒力.xlsx": make_standard,
        "回函_中达.xlsx": make_header_on_row1,
        "回函_冠达.xlsx": make_serial_date,
        "空模板_某厂.xlsx": make_broken,
    }
    saved: dict[str, Path] = {}
    for name, builder in samples.items():
        tmp = WORK / name
        builder(tmp)
        saved[name] = save_attachment(tmp.read_bytes(), ATTACH, name, "2026-12-12 09:30:00", logger)
        tmp.unlink()

    # ---- 解析 ----
    records, bad, order = [], [], []
    for name, path in saved.items():
        try:
            result = parse_workbook(path, rule, logger)
        except ExcelParseError as exc:
            bad.append({"file": name, "subject": "（自测）", "sender": "test@local",
                        "reason": str(exc), "headers": ""})
            logger.warning(f"预期内的解析失败：{name} → {exc}")
            continue
        logger.ok(f"{name}：表头第 {result.header_row} 行，数据第 {result.data_start_row} 行起，"
                  f"列 {result.col_start}-{result.col_end}，共 {result.row_count} 行")
        for h in result.headers:
            if h not in order:
                order.append(h)
        for row in result.rows:
            rec = {"供应商": name.split("_")[-1].replace(".xlsx", ""), "发件人": "自测",
                   "发件邮箱": "test@local", "邮件主题": "（离线自测）",
                   "邮件接收时间": "2026-12-12 09:30:00", "附件文件名": name,
                   "归档路径": str(path)}
            for i, h in enumerate(result.headers):
                rec[h] = row[i] if i < len(row) else ""
            records.append(rec)

    # ---- 出清单 ----
    report = write_report(OUT, records, bad, [], logger, order)
    logger.logger.info(f"自测清单：{report}")

    # ---- 断言 ----
    ok = True
    def check(condition: bool, text: str) -> None:
        nonlocal ok
        print(("  [通过] " if condition else "  [失败] ") + text)
        if not condition:
            ok = False

    print("\n===== 自测结果 =====")
    check(len(records) == 7, f"合并行数应为 7 行，实际 {len(records)} 行")
    check(len(bad) == 1, f"异常文件应为 1 个，实际 {len(bad)} 个")
    check(report.exists(), f"清单文件应已生成：{report.name}")
    dates = [r.get("交期", "") for r in records if r.get("交期")]
    check("2026-12-20" in dates, "常规日期列应原样保留")
    check("2026-12-24" in dates, "Excel 序列号 46380 应转成 2026-12-24")
    check("备注" in order, "结束列留空时应取到最后一个有数据的列（含备注）")
    check("品名" in order, "不同模板的列应纵向合并到同一张表")
    check(any(r.get("料号") == "PC-2001" for r in records), "列名归一后「物料编码」应并入「料号」列")
    check("物料编码" not in order, "归一后的原始列名不应再单独出现")
    check("交货日期" not in order, "「交货日期」应归一为「交期」")

    print(f"\n清单：{report}")
    print(f"日志：{LOGS}")
    print("结论：" + ("全部通过 ✔" if ok else "存在失败项，请检查上面的输出 ✘"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
