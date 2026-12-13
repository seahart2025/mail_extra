# -*- coding: utf-8 -*-
"""
excel_reader.py —— Excel 附件解析

采集规则的落地方式：
- 自动模式：拿业务关键词在前 12 行里找命中最多的一行当表头（对「上面压两三行标题」的模板有效）；
- 手动模式：完全按界面填写的表头行号、数据起始行号、起始列、结束列来取值，不做任何猜测。

两种模式共用同一套「二维网格 → 表头 + 数据行」的转换逻辑，
.xlsx/.xlsm 用 openpyxl 读，.xls 用 pandas + xlrd 读，读完全都转成二维列表再统一处理。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

# 表头里出现这些词，说明这列是日期，数字要按 Excel 序列号转日期
DATE_HINTS = ("日期", "交期", "交货", "时间", "到货")
MAX_COLS = 200
MAX_ROWS = 50000


class ExcelParseError(Exception):
    """解析失败，会写进「异常待核」表。"""


@dataclass
class ParseResult:
    headers: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    header_row: int = 0            # 实际使用的表头行（1 起，0 表示没找到）
    data_start_row: int = 0        # 实际数据起始行（1 起）
    col_start: str = "A"
    col_end: str = ""
    sheet_name: str = ""
    warnings: list[str] = field(default_factory=list)

    @property
    def row_count(self) -> int:
        return len(self.rows)


# ---------------------------------------------------------------------------
# 列字母 <-> 序号
# ---------------------------------------------------------------------------
def col_to_index(letter: str | int | None) -> int:
    """列字母转 1 起序号：A→1、Z→26、AA→27；数字原样返回。空值返回 0。"""
    if letter is None:
        return 0
    if isinstance(letter, int):
        return letter if letter > 0 else 0
    text = str(letter).strip().upper()
    if not text:
        return 0
    if text.isdigit():
        return int(text)
    if not re.fullmatch(r"[A-Z]{1,3}", text):
        return 0
    total = 0
    for ch in text:
        total = total * 26 + (ord(ch) - ord("A") + 1)
    return total


def index_to_col(index: int) -> str:
    """序号转列字母（1→A）。"""
    if index <= 0:
        return ""
    letters = ""
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters


# ---------------------------------------------------------------------------
# 单元格值转文本
# ---------------------------------------------------------------------------
def cell_to_text(value: Any) -> str:
    """把单元格值转成干净的文本，日期/数字/布尔都按业务习惯显示。"""
    if value is None:
        return ""
    if isinstance(value, datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, bool):
        return "是" if value else "否"
    if isinstance(value, float):
        if value != value:          # NaN
            return ""
        if value.is_integer():
            return str(int(value))
        return f"{value:.6f}".rstrip("0").rstrip(".")
    if isinstance(value, int):
        return str(value)
    return str(value).strip()


def _serial_to_date(value: Any) -> str:
    """Excel 日期序列号（45291 这种）转日期文本；不是合理序列号则原样返回。"""
    try:
        num = float(value)
    except Exception:
        return str(value)
    if 20000 <= num <= 80000:       # 约 1954 ~ 2119 年
        try:
            base = datetime(1899, 12, 30)
            from datetime import timedelta
            return (base + timedelta(days=num)).strftime("%Y-%m-%d")
        except Exception:
            return str(value)
    return str(value)


# ---------------------------------------------------------------------------
# 读取成二维网格
# ---------------------------------------------------------------------------
def _load_grid(path: Path, sheet_index: int) -> tuple[list[list[Any]], str]:
    """读取指定工作表为二维列表（第 0 行 = Excel 第 1 行）。"""
    suffix = path.suffix.lower()
    if suffix == ".xls":
        return _load_grid_xls(path, sheet_index)
    return _load_grid_openpyxl(path, sheet_index)


def _load_grid_openpyxl(path: Path, sheet_index: int) -> tuple[list[list[Any]], str]:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise ExcelParseError("缺少 openpyxl 库，无法读取 .xlsx/.xlsm") from exc

    try:
        # data_only=True 取缓存值；.xlsm 只读值，不保留宏
        wb = load_workbook(filename=str(path), data_only=True, read_only=False)
    except Exception as exc:
        raise ExcelParseError(f"文件打不开（可能已损坏或加密）：{exc}") from exc

    try:
        sheets = wb.worksheets
        if not sheets:
            raise ExcelParseError("工作簿里没有任何工作表")
        idx = (sheet_index or 1) - 1
        if idx < 0 or idx >= len(sheets):
            raise ExcelParseError(f"工作表序号 {sheet_index} 超出范围（共 {len(sheets)} 个）")
        ws = sheets[idx]
        max_row = min(ws.max_row or 1, MAX_ROWS)
        max_col = min(ws.max_column or 1, MAX_COLS)
        grid: list[list[Any]] = []
        for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col, values_only=True):
            grid.append(list(row))
        return grid, ws.title
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _load_grid_xls(path: Path, sheet_index: int) -> tuple[list[list[Any]], str]:
    """老 .xls 用 pandas + xlrd；没装 xlrd 时给出明确提示，不静默失败。"""
    try:
        import pandas as pd
    except ImportError as exc:
        raise ExcelParseError("缺少 pandas，无法读取 .xls") from exc
    try:
        import xlrd  # noqa: F401
    except ImportError as exc:
        raise ExcelParseError("读取 .xls 需要 xlrd 库，请执行：pip install xlrd") from exc

    try:
        sheets = pd.read_excel(str(path), sheet_name=None, header=None, engine="xlrd")
    except Exception as exc:
        raise ExcelParseError(f"文件打不开（可能已损坏或加密）：{exc}") from exc

    names = list(sheets.keys())
    if not names:
        raise ExcelParseError("工作簿里没有任何工作表")
    idx = (sheet_index or 1) - 1
    if idx < 0 or idx >= len(names):
        raise ExcelParseError(f"工作表序号 {sheet_index} 超出范围（共 {len(names)} 个）")
    df = sheets[names[idx]].head(MAX_ROWS).iloc[:, :MAX_COLS]
    grid = [[None if pd.isna(v) else v for v in row] for row in df.values.tolist()]
    return grid, str(names[idx])


# ---------------------------------------------------------------------------
# 网格 → 表头 + 数据
# ---------------------------------------------------------------------------
def _row_is_empty(row: list[Any], c1: int, c2: int) -> bool:
    for value in row[c1 - 1:c2]:
        if value is not None and str(value).strip() != "":
            return False
    return True


_NOTE_PREFIX = ("说明", "备注", "以上", "合计", "小计", "签字", "审核", "编制", "制表",
                "填写", "注意", "温馨提示")
_NOTE_WORDS = ("使用说明", "填写说明", "备注：", "备注:", "说明：", "说明:")


def _row_is_note(texts: list[str]) -> bool:
    """判断这一行是不是表格尾巴上的说明 / 合计 / 签批行，而不是真实数据。

    判据刻意保守：非空单元格不超过 2 个、整行文字不超过 40 字，
    且以冒号结尾或命中说明类关键词。宁可漏判（多留一行，人工删掉），
    也不误杀——把真数据吞掉比多一行糟得多。
    """
    filled = [t.strip() for t in texts if t and t.strip()]
    if not filled or len(filled) > 2:
        return False
    joined = "".join(filled)
    if len(joined) > 40:
        return False
    if joined.endswith(("：", ":")):
        return True
    if any(word in joined for word in _NOTE_WORDS):
        return True
    return any(joined.startswith(prefix) for prefix in _NOTE_PREFIX)


def _detect_header_row(grid: list[list[Any]], c1: int, c2: int, keywords: list[str]) -> tuple[int, int]:
    """在前 12 行里找关键词命中最多的一行，返回 (行号 1 起, 命中数)。"""
    best_row, best_hits = 0, 0
    for r in range(1, min(12, len(grid)) + 1):
        cells = [cell_to_text(v) for v in grid[r - 1][c1 - 1:c2]]
        cells = [c for c in cells if c]
        hits = sum(1 for c in cells if any(k in c for k in keywords))
        if hits > best_hits:
            best_row, best_hits = r, hits
    return best_row, best_hits


def _unique_headers(headers: list[str], start_col: int) -> list[str]:
    """空列名补「列X」，重名加 _2/_3，保证输出表头唯一。"""
    seen: dict[str, int] = {}
    out: list[str] = []
    for offset, name in enumerate(headers):
        name = (name or "").replace("\n", "").replace("\r", "").strip()
        if not name:
            name = f"列{index_to_col(start_col + offset)}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        out.append(name)
    return out


def parse_column_map(text: str) -> dict[str, list[str]]:
    """解析列名归一配置，格式：每行「标准列名 = 别名1, 别名2」。

    例：
        料号 = 物料编码, 物料号, 图号
        交期 = 交货日期, 到货日期
    """
    rules: dict[str, list[str]] = {}
    if not text:
        return rules
    for line in str(text).splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        std, sep, aliases = line.partition("=")
        if not sep:
            continue
        std = std.strip()
        if not std:
            continue
        items = [a.strip() for a in re.split(r"[,，;、|]+", aliases) if a.strip()]
        rules[std] = items
    return rules


def apply_column_map(headers: list[str], rules: dict[str, list[str]]) -> tuple[list[str], list[str]]:
    """把别名列名换成标准列名；返回 (新列名, 生效的映射说明)。"""
    if not rules:
        return headers, []
    mapped: list[str] = []
    notes: list[str] = []
    for name in headers:
        target = name
        for std, aliases in rules.items():
            if name == std:
                target = name
                break
            if name in aliases:
                target = std
                notes.append(f"{name}→{std}")
                break
        mapped.append(target)
    return mapped, notes


def parse_workbook(path: str | Path, rule: dict, logger=None) -> ParseResult:
    """按采集规则解析一个工作簿，返回表头与数据行（全部为文本）。"""
    path = Path(path)
    if not path.exists():
        raise ExcelParseError("文件不存在")
    if path.stat().st_size == 0:
        raise ExcelParseError("文件为空（0 字节）")

    sheet_index = int(rule.get("sheet_index") or 1)
    grid, sheet_name = _load_grid(path, sheet_index)
    if not grid:
        raise ExcelParseError("工作表没有内容")

    # 列范围：结束列留空则取最后一个有数据的列
    c1 = col_to_index(rule.get("col_start") or "A") or 1
    c2 = col_to_index(rule.get("col_end") or "")
    if not c2:
        c2 = 0
        for row in grid[:200]:
            for i in range(len(row) - 1, c2, -1):
                if row[i] is not None and str(row[i]).strip() != "":
                    c2 = i + 1
                    break
        c2 = max(c2, c1)
    if c2 < c1:
        c1, c2 = c2, c1
    if c1 < 1:
        c1 = 1

    keywords = [k.strip() for k in re.split(r"[,，;、\s]+", rule.get("header_keywords") or "") if k.strip()]
    mode = (rule.get("mode") or "auto").lower()
    warnings: list[str] = []

    if mode == "manual":
        header_row = max(1, int(rule.get("header_row") or 1))
        if header_row > len(grid):
            raise ExcelParseError(f"指定的表头行 {header_row} 超出工作表行数（共 {len(grid)} 行）")
        if _row_is_empty(grid[header_row - 1], c1, c2):
            warnings.append(f"第 {header_row} 行（指定表头）为空，表头可能填错了行号")
    else:
        header_row, hits = _detect_header_row(grid, c1, c2, keywords)
        if not header_row or hits < 2:
            fallback = max(1, int(rule.get("header_row") or 1))
            if fallback > len(grid):
                raise ExcelParseError(f"回退表头行 {fallback} 超出工作表行数（共 {len(grid)} 行）")
            # 表头行至少要有多列有内容，才算「表格」；
            # 只有一列（如「本月无交货」「谢谢」）说明这份回函根本没有表格结构。
            non_empty = sum(1 for v in grid[fallback - 1][c1 - 1:c2] if cell_to_text(v))
            if non_empty < 2:
                raise ExcelParseError(
                    "未识别到表格表头：该行只有一列有内容，可能不是数据表"
                    "（或回函没有使用模板）"
                )
            header_row = fallback
            warnings.append(f"自动探测未找到明显表头（最高命中 {hits} 个关键词），已回退到第 {header_row} 行")

    # 表头取值
    raw_headers = [cell_to_text(v) for v in grid[header_row - 1][c1 - 1:c2]]
    # 合并单元格表头：只有左上角有值，向右填充让每一列都有名字
    if rule.get("ffill_header", True):
        filled: list[str] = []
        last = ""
        for name in raw_headers:
            if name:
                last = name
            filled.append(last if not name else name)
        raw_headers = filled

    # 数据起始行
    if mode == "manual":
        data_start = max(1, int(rule.get("data_start_row") or (header_row + 1)))
        if data_start <= header_row:
            data_start = header_row + 1
            warnings.append(f"数据起始行不大于表头行，已自动调整为第 {data_start} 行")
    else:
        data_start = header_row + 1
        user_start = int(rule.get("data_start_row") or 0)
        if user_start > data_start:      # 用户显式要求更晚开始，尊重配置
            data_start = user_start

    if data_start > len(grid):
        raise ExcelParseError(f"数据起始行 {data_start} 超出工作表行数（共 {len(grid)} 行）")

    headers = _unique_headers(raw_headers, c1)

    # 列名归一（可选）：把各供应商的不同叫法收拢到同一列，避免明细表越拼越宽
    mapped, map_notes = apply_column_map(headers, parse_column_map(rule.get("column_map") or ""))
    if map_notes:
        headers = _unique_headers(mapped, c1)
        warnings.append(f"列名归一 {len(map_notes)} 项：" + "、".join(map_notes[:8]))

    # 有效性校验：多数列名都是「列A/列B」这类自动补的名字，说明这一行根本不是表头
    # （常见于「本月无交货」「谢谢」这种没有表格结构的回函），应进异常表而不是凑数据。
    synthetic = sum(1 for h in headers if re.fullmatch(r"列[A-Z]{1,3}(_\d+)?", h))
    if synthetic and synthetic >= max(1, (len(headers) + 1) // 2):
        raise ExcelParseError(
            f"未识别到有效表头（第 {header_row} 行有 {synthetic}/{len(headers)} 列没有列名），"
            "请核对该附件的表头行号，或改用「按固定行号采集」"
        )

    rows: list[list[str]] = []
    skip_empty = bool(rule.get("skip_empty_rows", True))
    convert_date = bool(rule.get("convert_serial_date", True))
    date_cols = [i for i, h in enumerate(headers) if any(k in h for k in DATE_HINTS)] if convert_date else []
    note_rows = 0

    for r in range(data_start, len(grid) + 1):
        raw_row = grid[r - 1][c1 - 1:c2]
        if skip_empty and _row_is_empty(grid[r - 1], c1, c2):
            continue
        texts: list[str] = []
        for i, value in enumerate(raw_row):
            text = cell_to_text(value)
            if i in date_cols and text and re.fullmatch(r"\d{5}(\.\d+)?", text):
                text = _serial_to_date(text)
            texts.append(text)
        # 表格尾巴上的「使用说明：」「合计」「制表人」这类行不是数据，别混进清单
        if _row_is_note(texts):
            note_rows += 1
            continue
        rows.append(texts)

    if note_rows:
        warnings.append(f"跳过 {note_rows} 行说明/签批行（如「使用说明：」），未计入明细")

    # 全是空行：视为模板壳，直接报异常，避免汇总表里塞一堆空记录
    if not rows:
        raise ExcelParseError(f"第 {data_start} 行往后没有取到任何数据，请检查行号与列范围配置")

    return ParseResult(
        headers=headers,
        rows=rows,
        header_row=header_row,
        data_start_row=data_start,
        col_start=index_to_col(c1),
        col_end=index_to_col(c2),
        sheet_name=sheet_name,
        warnings=warnings,
    )
