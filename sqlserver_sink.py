# -*- coding: utf-8 -*-
"""
sqlserver_sink.py —— 把汇总明细写入 SQL Server 指定表

设计要点：
1. pyodbc 与 ODBC 驱动都是「可选依赖」：缺了只影响入库，不影响采集与 Excel 输出；
2. 表不存在时按数据自动建表（类型按样本推断，全空/文本一律 NVARCHAR）；
3. 表已存在时只写「两边都有」的列，多出来的列忽略并在日志里说明，避免因表结构版本不一致整体失败；
4. 批量插入用 fast_executemany，几百上千行几秒完成。
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any


class SqlSinkError(Exception):
    """入库失败。"""


class SqlDriverMissing(SqlSinkError):
    """缺少 pyodbc 或 ODBC 驱动。"""


def available_drivers() -> list[str]:
    """列出本机已安装的 ODBC 驱动，界面下拉框用。"""
    try:
        import pyodbc
    except ImportError:
        return []
    try:
        return [d for d in pyodbc.drivers() if "SQL Server" in d]
    except Exception:
        return []


def pyodbc_ready() -> tuple[bool, str]:
    """检查 pyodbc 是否可用，返回 (是否可用, 说明)。"""
    try:
        import pyodbc  # noqa: F401
    except ImportError:
        return False, "未安装 pyodbc，请执行：pip install pyodbc --user"
    drivers = available_drivers()
    if not drivers:
        return False, "未检测到 SQL Server ODBC 驱动，请安装 Microsoft ODBC Driver 17/18 for SQL Server"
    return True, "可用驱动：" + "、".join(drivers)


def _quote_ident(name: str) -> str:
    """安全加方括号并转义右括号，防止表名/列名里的特殊字符破坏 SQL。"""
    return "[" + str(name).replace("]", "]]") + "]"


def split_table_name(table: str) -> tuple[str, str]:
    """拆分 schema.table；没写 schema 时默认 dbo。"""
    raw = (table or "").strip()
    if not raw:
        return "dbo", "MailAttachDetail"
    if "." in raw:
        schema, _, name = raw.rpartition(".")
        return (schema or "dbo"), name
    return "dbo", raw


def sanitize_column_name(name: str) -> str:
    """列名清洗：去换行、去方括号、限长 120；中文列名 SQL Server 支持，予以保留。"""
    text = re.sub(r"[\r\n\t\[\]]", "", str(name or "")).strip()
    if not text:
        text = "col"
    return text[:120]


def infer_sql_type(values: list[str]) -> str:
    """按样本推断列类型：整数→BIGINT，小数→DECIMAL(18,4)，其余 NVARCHAR(MAX)。"""
    samples = [str(v).strip() for v in values if str(v).strip() != ""][:200]
    if not samples:
        return "NVARCHAR(500)"
    int_ok = all(re.fullmatch(r"-?\d{1,18}", s) for s in samples)
    if int_ok:
        return "BIGINT"
    dec_ok = all(re.fullmatch(r"-?\d{1,16}(\.\d{1,4})?", s) for s in samples)
    if dec_ok:
        return "DECIMAL(18,4)"
    longest = max(len(s) for s in samples)
    if longest <= 100:
        return f"NVARCHAR({min(500, max(50, longest * 2))})"
    return "NVARCHAR(MAX)"


def _to_param(text: Any, sql_type: str) -> Any:
    """把文本转成 pyodbc 可传的参数值。"""
    if text is None:
        return None
    value = str(text).strip()
    if value == "":
        return None
    if sql_type == "BIGINT":
        try:
            return int(value)
        except Exception:
            return None
    if sql_type.startswith("DECIMAL"):
        try:
            return float(value)
        except Exception:
            return None
    return value[:4000] if sql_type.startswith("NVARCHAR(") else value


class SqlServerSink:
    def __init__(self, cfg: dict, logger=None):
        self.cfg = cfg or {}
        self.log = logger

    # ------------------------------------------------------------ 连接
    def _conn_str(self) -> str:
        cfg = self.cfg
        driver = cfg.get("driver") or "ODBC Driver 17 for SQL Server"
        parts = [f"DRIVER={{{driver}}}"]
        server = (cfg.get("server") or "").strip()
        port = cfg.get("port")
        if port:
            parts.append(f"SERVER={server},{int(port)}")
        else:
            parts.append(f"SERVER={server}")
        parts.append(f"DATABASE={cfg.get('database') or ''}")
        if (cfg.get("auth") or "sql").lower() == "windows":
            parts.append("Trusted_Connection=yes")
        else:
            parts.append(f"UID={cfg.get('user') or ''}")
            parts.append(f"PWD={cfg.get('password') or ''}")
        # 新驱动（ODBC Driver 17/18）才有这两个参数，老驱动会报「无效连接字符串属性」
        if "ODBC Driver" in driver:
            parts.append("TrustServerCertificate=yes")
            parts.append("Encrypt=no")
        parts.append("Connection Timeout=20")
        return ";".join(parts)

    def connect(self):
        try:
            import pyodbc
        except ImportError as exc:
            raise SqlDriverMissing("未安装 pyodbc，SQL Server 导入功能不可用（pip install pyodbc --user）") from exc
        try:
            return pyodbc.connect(self._conn_str())
        except Exception as exc:
            raise SqlSinkError(f"连接 SQL Server 失败：{exc}") from exc

    def test(self) -> str:
        conn = self.connect()
        try:
            cur = conn.cursor()
            cur.execute("SELECT @@VERSION")
            row = cur.fetchone()
            version = (row[0] if row else "").splitlines()[0] if row else ""
            schema, table = split_table_name(self.cfg.get("table"))
            cur.execute(
                "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA=? AND TABLE_NAME=?",
                (schema, table),
            )
            exists = cur.fetchone()[0]
            return f"连接成功。{version[:60]}…；目标表 {schema}.{table} {'已存在' if exists else '不存在（导入时自动创建）'}。"
        finally:
            conn.close()

    # ------------------------------------------------------------ 建表
    def _ensure_table(self, cur, schema: str, table: str, columns: list[str], rows: list[list[str]]) -> dict[str, str]:
        """确保表存在，返回 {列名: SQL 类型}。"""
        cur.execute(
            "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA=? AND TABLE_NAME=?",
            (schema, table),
        )
        exists = cur.fetchone()[0] > 0

        types: dict[str, str] = {}
        for idx, col in enumerate(columns):
            samples = [row[idx] if idx < len(row) else "" for row in rows[:200]]
            types[col] = infer_sql_type(samples)

        if exists:
            # 已有表：只取交集列，缺的列在日志里提示
            cur.execute(
                """SELECT COLUMN_NAME, DATA_TYPE, CHARACTER_MAXIMUM_LENGTH
                   FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA=? AND TABLE_NAME=?""",
                (schema, table),
            )
            db_cols = {r[0]: (r[1], r[2]) for r in cur.fetchall()}
            missing = [c for c in columns if c not in db_cols]
            if missing and self.log:
                self.log.warning("目标表缺少以下列，本次不写入这些列：" + "、".join(missing[:10]))
            return {c: (db_cols[c][0] or "NVARCHAR") for c in columns if c in db_cols}

        if not self.cfg.get("auto_create", True):
            raise SqlSinkError(f"目标表 {schema}.{table} 不存在，且未勾选「自动建表」")

        col_defs = ", ".join(f"{_quote_ident(c)} {types[c]} NULL" for c in columns)
        sql = (
            f"IF OBJECT_ID(N'{schema}.{table}', N'U') IS NULL "
            f"CREATE TABLE {_quote_ident(schema)}.{_quote_ident(table)} ({col_defs})"
        )
        cur.execute(sql)
        if self.log:
            self.log.ok(f"已在 {schema}.{table} 建表，共 {len(columns)} 列")
        return types

    # ------------------------------------------------------------ 导入
    def import_records(self, headers: list[str], rows: list[list[str]]) -> int:
        """把明细写入目标表，返回实际写入行数。"""
        if not rows:
            return 0
        schema, table = split_table_name(self.cfg.get("table"))
        columns = [sanitize_column_name(h) for h in headers]
        # 表头清洗后可能重名，去重保证 INSERT 列不重复
        seen: set[str] = set()
        final_cols: list[str] = []
        for col in columns:
            name = col
            i = 2
            while name in seen:
                name = f"{col}_{i}"
                i += 1
            seen.add(name)
            final_cols.append(name)

        batch_size = max(1, int(self.cfg.get("batch_size") or 500))
        conn = self.connect()
        try:
            cur = conn.cursor()
            cur.fast_executemany = True
            types = self._ensure_table(cur, schema, table, final_cols, rows)
            write_cols = [c for c in final_cols if c in types]
            if not write_cols:
                raise SqlSinkError("目标表与采集数据没有任何同名列，请检查表名或表结构")
            index_map = {c: final_cols.index(c) for c in write_cols}

            if self.cfg.get("truncate_before"):
                cur.execute(f"TRUNCATE TABLE {_quote_ident(schema)}.{_quote_ident(table)}")
                if self.log:
                    self.log.info("已按要求清空目标表（TRUNCATE）")

            col_sql = ", ".join(_quote_ident(c) for c in write_cols)
            placeholders = ", ".join("?" for _ in write_cols)
            insert_sql = (f"INSERT INTO {_quote_ident(schema)}.{_quote_ident(table)} "
                          f"({col_sql}) VALUES ({placeholders})")

            total = 0
            for start in range(0, len(rows), batch_size):
                chunk = rows[start:start + batch_size]
                params = []
                for row in chunk:
                    params.append(tuple(
                        _to_param(row[index_map[c]] if index_map[c] < len(row) else "",
                                  types.get(c, "NVARCHAR(500)"))
                        for c in write_cols
                    ))
                cur.executemany(insert_sql, params)
                conn.commit()
                total += len(chunk)
                if self.log:
                    self.log.info(f"已写入 {total}/{len(rows)} 行…")
            if self.log:
                self.log.ok(f"SQL Server 导入完成：{schema}.{table}，共 {total} 行")
            return total
        except SqlSinkError:
            raise
        except Exception as exc:
            try:
                conn.rollback()
            except Exception:
                pass
            raise SqlSinkError(f"写入失败：{exc}") from exc
        finally:
            conn.close()
