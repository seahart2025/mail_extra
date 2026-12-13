# -*- coding: utf-8 -*-
"""
report_writer.py —— 汇总清单输出

输出单个 .xlsx，四张工作表：
- 明细        所有附件纵向合并，最左是来源列（可回溯到具体邮件）
- 按供应商汇总 附件数、记录数、料号数
- 异常待核    解析失败的附件与实际表头，供人工补映射
- 运行日志    最近 30 轮的关键数字

形式约定：列宽按内容估算、冻结前两行与来源列、自动筛选、表头深蓝底白字。
文件名带时间戳，永不覆盖历史版本（避免「采购同事正开着文件」导致的写入失败）。
"""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# 明细表最左侧的来源列（顺序固定，采购打开第一眼就知道这行是谁家的）
BASE_COLUMNS = ["供应商", "发件人", "发件邮箱", "邮件主题", "邮件接收时间", "附件文件名", "归档路径"]

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=10)
ZEBRA_FILL = PatternFill("solid", fgColor="F2F6FC")
THIN = Side(style="thin", color="D6DEE8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _to_cell_value(text: str) -> Any:
    """文本转单元格值：纯整数/小数写成数字便于求和，其余保持文本。"""
    if text is None:
        return ""
    if isinstance(text, (int, float)):
        return text
    value = str(text).strip()
    if not value:
        return ""
    if len(value) <= 15 and value.lstrip("-").isdigit():
        try:
            return int(value)
        except Exception:
            return value
    if len(value) <= 20 and value.replace(".", "", 1).replace("-", "", 1).isdigit() and value.count(".") <= 1:
        try:
            return float(value)
        except Exception:
            return value
    return value[:32000]     # Excel 单元格上限 32767 字符


def _autofit(ws, headers: list[str], rows: list[list[Any]], width_limits: dict[str, int] | None = None) -> None:
    """按内容估算列宽：中文按 2 个字符宽度、上限 42，来源列放宽。"""
    width_limits = width_limits or {}
    for idx, header in enumerate(headers, start=1):
        limit = width_limits.get(header, 42)
        width = len(str(header)) * 2 + 4
        for row in rows[:300]:                    # 采样前 300 行即可
            cell = row[idx - 1] if idx - 1 < len(row) else ""
            text = str(cell or "")
            visual = sum(2 if ord(ch) > 127 else 1 for ch in text)
            width = max(width, min(visual + 3, limit))
        ws.column_dimensions[get_column_letter(idx)].width = max(9, min(width, limit))


def _write_sheet(ws, headers: list[str], rows: list[list[Any]],
                 freeze: str = "A2", width_limits: dict[str, int] | None = None,
                 number_formats: dict[int, str] | None = None) -> None:
    """按统一风格写一张表：表头、斑马纹、边框、冻结、筛选、列宽。"""
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 26

    for row_index, row in enumerate(rows, start=2):
        ws.append(row)
        for col_index, cell in enumerate(ws[row_index], start=1):
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            if row_index % 2 == 0:
                cell.fill = ZEBRA_FILL
            if number_formats and col_index in number_formats:
                cell.number_format = number_formats[col_index]

    if headers:
        last_col = get_column_letter(len(headers))
        ws.auto_filter.ref = f"A1:{last_col}{max(2, len(rows) + 1)}"
    ws.freeze_panes = freeze
    _autofit(ws, headers, rows, width_limits)


_NOT_DATE_HINTS = ("原因", "说明", "备注", "状态", "方式", "地点", "单号")
_MATERIAL_HINTS = ("料号", "物料", "图号", "编码", "货号", "型号")
_MATERIAL_EXCL = ("名称", "规格", "数量", "单位", "描述")


def _looks_like_date(text: str) -> bool:
    """粗判是否像日期：2026-12-20 / 2026/12/20 / 2026年12月20日 / 12月20日。"""
    return bool(re.search(r"(\d{4}\s*[-/.年]\s*\d{1,2})|(\d{1,2}\s*月\s*\d{1,2})", text))


def _normalize_date_text(text: str) -> str:
    """把各种日期写法统一成 YYYY-MM-DD，保证排序正确；认不出的原样返回。"""
    match = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", text)
    if match:
        return f"{int(match.group(1)):04d}-{int(match.group(2)):02d}-{int(match.group(3)):02d}"
    return text


def build_supplier_summary(records: list[dict],
                          invoice_records: list[dict] | None = None) -> tuple[list[str], list[list[Any]]]:
    """按供应商汇总：附件数、记录数、涉及料号数、最早/最晚日期。

    两个易错点（真实回函上踩出来的）：
    1. 「不能及时交货原因」也含「交货」二字，当日期列会把备注文字算成日期 → 先按词排除，再校验值像不像日期；
    2. 各家料号列叫法不同（提货料号 / 物料编码 / 图号）→ 按关键词前缀匹配，别写死列名。
    """
    suppliers: dict[str, dict] = {}
    # 列名取所有记录的并集，避免只认第一份模板
    all_keys: set[str] = set()
    for rec in records:
        all_keys.update(rec.keys())

    def _is_date_col(key: str) -> bool:
        key = str(key)
        if any(bad in key for bad in _NOT_DATE_HINTS):
            return False
        return any(hint in key for hint in ("交期", "交货", "到货", "日期", "时间"))

    def _is_material_col(key: str) -> bool:
        key = str(key)
        if any(bad in key for bad in _MATERIAL_EXCL):
            return False
        return any(hint in key for hint in _MATERIAL_HINTS)

    date_columns = [k for k in all_keys if _is_date_col(k)]
    material_keys = [k for k in all_keys if _is_material_col(k)]

    for rec in records:
        name = str(rec.get("供应商") or "未知")
        node = suppliers.setdefault(name, {"files": set(), "rows": 0, "dates": [], "materials": set()})
        node["files"].add(str(rec.get("附件文件名") or ""))
        node["rows"] += 1
        for col in date_columns:
            value = str(rec.get(col) or "").strip()
            if value and _looks_like_date(value):   # 过滤「月底」「待定」「7-10 工作日」
                node["dates"].append(_normalize_date_text(value))
        for key in material_keys:
            value = str(rec.get(key) or "").strip()
            if value:
                node["materials"].add(value)

    headers = ["供应商", "附件数", "记录数", "涉及料号数", "发票数", "最早日期", "最晚日期"]
    # 发票按供应商单独计数：表格与发票是两条线，混在一个数字里会看不明白
    inv_by_supplier: dict[str, int] = {}
    for row in (invoice_records or []):
        key = str(row.get("供应商") or "未知")
        inv_by_supplier[key] = inv_by_supplier.get(key, 0) + 1
    for name in inv_by_supplier:
        suppliers.setdefault(name, {"files": set(), "rows": 0, "dates": [], "materials": set()})

    rows: list[list[Any]] = []
    all_dates: list[str] = []
    all_files: set[str] = set()
    all_materials: set[str] = set()
    for name, node in sorted(suppliers.items(), key=lambda kv: (-kv[1]["rows"], kv[0])):
        dates = sorted(node["dates"])
        all_dates.extend(dates)
        all_files |= node["files"]
        all_materials |= node["materials"]
        rows.append([
            name, len(node["files"]), node["rows"], len(node["materials"]),
            inv_by_supplier.get(name, 0),
            dates[0] if dates else "", dates[-1] if dates else "",
        ])
    rows.append([
        "合计", len(all_files), len(records), len(all_materials),
        sum(inv_by_supplier.values()),
        min(all_dates) if all_dates else "", max(all_dates) if all_dates else "",
    ])
    return headers, rows


def write_report(out_dir: str | Path,
                 records: list[dict],
                 bad_records: list[dict],
                 run_rows: list[dict],
                 logger=None,
                 extra_columns: list[str] | None = None,
                 invoice_records: list[dict] | None = None) -> Path:
    """生成汇总工作簿，返回文件路径。

    records          每行是 dict，键为基础列 + 各附件解析出的列
    bad_records      异常记录（附件文件名 / 邮件主题 / 发件人 / 失败原因 / 实际表头）
    run_rows         台账里的最近运行记录
    invoice_records  发票/凭证类附件（PDF、OFD、图片），只登记不解析
    """
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = out_dir / f"邮件附件汇总_{stamp}.xlsx"
    if target.exists():                       # 同秒重复触发时避免覆盖
        target = out_dir / f"邮件附件汇总_{stamp}_2.xlsx"

    # 动态列：基础列之后按首次出现顺序追加
    dynamic: list[str] = []
    seen = set(BASE_COLUMNS)
    for col in (extra_columns or []):
        if col not in seen:
            dynamic.append(col)
            seen.add(col)
    for rec in records:
        for key in rec.keys():
            if key not in seen:
                dynamic.append(key)
                seen.add(key)
    headers = BASE_COLUMNS + dynamic

    matrix: list[list[Any]] = []
    for rec in records:
        matrix.append([_to_cell_value(rec.get(col, "")) for col in headers])

    wb = Workbook()

    # ---------------- 明细 ----------------
    ws = wb.active
    ws.title = "明细"
    limits = {"供应商": 26, "发件人": 20, "发件邮箱": 30, "邮件主题": 46,
              "邮件接收时间": 20, "附件文件名": 40, "归档路径": 30}
    _write_sheet(ws, headers, matrix, freeze="D2", width_limits=limits)

    # ---------------- 发票附件 ----------------
    invoices = invoice_records or []
    if invoices:
        inv_headers = ["供应商", "发件人", "发件邮箱", "邮件主题", "邮件接收时间",
                       "附件文件名", "文件类型", "大小(KB)", "归档路径"]
        inv_matrix = [[_to_cell_value(row.get(h, "")) for h in inv_headers] for row in invoices]
        ws_inv = wb.create_sheet("发票附件")
        _write_sheet(ws_inv, inv_headers, inv_matrix, freeze="A2",
                     width_limits={"供应商": 26, "发件邮箱": 30, "邮件主题": 46,
                                   "附件文件名": 40, "归档路径": 40})

    # ---------------- 按供应商汇总 ----------------
    sum_headers, sum_rows = build_supplier_summary(records, invoice_records)
    ws2 = wb.create_sheet("按供应商汇总")
    _write_sheet(ws2, sum_headers, sum_rows, freeze="A2")

    # ---------------- 异常待核 ----------------
    bad_headers = ["附件文件名", "邮件主题", "发件人", "失败原因", "实际表头"]
    bad_matrix = [[
        _to_cell_value(b.get("file", "")), _to_cell_value(b.get("subject", "")),
        _to_cell_value(b.get("sender", "")), _to_cell_value(b.get("reason", "")),
        _to_cell_value(b.get("headers", "")),
    ] for b in bad_records]
    ws3 = wb.create_sheet("异常待核")
    _write_sheet(ws3, bad_headers, bad_matrix, freeze="A2", width_limits={"失败原因": 60, "实际表头": 60})

    # ---------------- 运行日志 ----------------
    run_headers = ["轮次", "开始时间", "结束时间", "扫描邮件", "新增附件", "合并行数", "异常数", "结果"]
    run_matrix = [[
        r.get("run_id", ""), r.get("started_at", ""), r.get("finished_at", ""),
        r.get("mail_cnt", 0), r.get("attach_cnt", 0), r.get("row_cnt", 0),
        r.get("bad_cnt", 0), r.get("result", ""),
    ] for r in run_rows]
    ws4 = wb.create_sheet("运行日志")
    _write_sheet(ws4, run_headers, run_matrix, freeze="A2")

    # 保存：文件被占用时不报错，自动改存带时间后缀的副本
    try:
        wb.save(str(target))
    except PermissionError:
        target = out_dir / f"邮件附件汇总_{stamp}_conflict.xlsx"
        wb.save(str(target))
        if logger:
            logger.warning(f"目标文件被占用，已改存为：{target.name}")
    finally:
        try:
            wb.close()
        except Exception:
            pass

    if logger:
        logger.ok(f"汇总清单已生成：{target}（{len(records)} 行 / {len(bad_records)} 个异常）")
    return target
