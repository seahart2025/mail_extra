# -*- coding: utf-8 -*-
"""
collector_service.py —— 采集流水线编排

一条单向流水线，任何一环失败都不影响已落盘的数据：
    IMAP 采集 → 附件落盘（年月目录 + 哈希） → 台账登记 → 解析 → 纵向合并 → 出清单 → 可选入库

关键约定：
- 单附件失败只进「异常待核」，不中断整批（一颗老鼠屎不坏一锅汤）；
- 附件先落地再解析，解析代码有 bug 也能换个脚本重跑；
- 整轮成功才写 run_log 的 ok 状态，失败轮次靠下一次重叠窗口自动补。
"""
from __future__ import annotations

import hashlib
import os
import shutil
import tempfile
import threading
from dataclasses import dataclass, field
from datetime import datetime
from email.utils import parseaddr
from pathlib import Path
from typing import Callable

from config import ensure_dirs
from excel_reader import ExcelParseError, parse_workbook
from ledger import Ledger
from mail_engine import ImapCollector, MailItem, ScanStats
from mail_reply import AutoReplier
from report_writer import BASE_COLUMNS, write_report
from sqlserver_sink import SqlSinkError, SqlServerSink


@dataclass
class RunSummary:
    mail_scanned: int = 0
    mail_matched: int = 0
    new_attachments: int = 0
    parsed_ok: int = 0
    row_cnt: int = 0
    bad_cnt: int = 0
    invoice_cnt: int = 0                     # 发票/凭证类附件个数
    replied_cnt: int = 0                     # 本轮自动回复成功的封数
    excel_path: str = ""
    sql_inserted: int = 0
    elapsed: float = 0.0
    status: str = "ok"                       # ok / partial / failed
    message: str = ""
    bad_records: list[dict] = field(default_factory=list)
    invoice_records: list[dict] = field(default_factory=list)

    @property
    def status_cn(self) -> str:
        return {"ok": "成功", "partial": "部分成功", "failed": "失败"}.get(self.status, self.status)


# ---------------------------------------------------------------------------
# 附件落盘（原子写 + 哈希防重）
# ---------------------------------------------------------------------------
def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def save_attachment(data: bytes, base_dir: str | Path, file_name: str,
                    date_text: str, logger=None) -> Path:
    """按「年/月」归档，文件名尾部拼哈希前 16 位；先写临时文件再原子改名。"""
    base = Path(base_dir)
    try:
        dt = datetime.strptime((date_text or "")[:10], "%Y-%m-%d")
    except Exception:
        dt = datetime.now()
    folder = base / f"{dt.year:04d}" / f"{dt.month:02d}"
    folder.mkdir(parents=True, exist_ok=True)

    stem = Path(file_name).stem[:80] or "attachment"
    suffix = Path(file_name).suffix or ".xlsx"
    digest = sha256_bytes(data)
    target = folder / f"{stem}_{digest[:16]}{suffix}"

    if target.exists() and target.stat().st_size == len(data):
        if logger:
            logger.info(f"附件已存在，直接复用：{target.name}")
        return target

    fd, tmp_path = tempfile.mkstemp(dir=str(folder), suffix=".part")
    try:
        with os.fdopen(fd, "wb") as fp:
            fp.write(data)
            fp.flush()
            os.fsync(fp.fileno())            # 真正落盘再改名
        shutil.move(tmp_path, str(target))
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise
    return target


def _sender_text(item: MailItem) -> str:
    """台账里存「显示名 <邮箱>」：只存邮箱会把「亿千电子」退化成「QQ」。"""
    name = (item.sender_name or "").strip()
    addr = (item.sender_email or "").strip()
    if name and addr:
        return f"{name} <{addr}>"
    return name or addr


def guess_supplier(sender_name: str, sender_email: str) -> str:
    """供应商名称：优先发件人显示名，其次从域名主体推导，都不做模糊匹配。"""
    name = (sender_name or "").strip().strip('"').strip("'").replace("\u3000", " ").strip()
    if name and "@" not in name and len(name) <= 40:
        return name
    domain = (sender_email or "").split("@")[-1].lower()
    if domain:
        parts = [p for p in domain.split(".") if p and p not in ("com", "cn", "net", "org", "corp", "co")]
        if parts:
            return parts[0].upper()
        return domain
    return "未知"


# ---------------------------------------------------------------------------
# 采集服务
# ---------------------------------------------------------------------------
class CollectorService:
    def __init__(self, cfg: dict, logger, stop_event: threading.Event | None = None):
        self.cfg = cfg
        self.log = logger
        self.stop_event = stop_event or threading.Event()
        ensure_dirs(cfg)
        self.ledger = Ledger(cfg["paths"]["ledger_path"])

    # ------------------------------------------------------------ 主流程
    def run(self, progress: Callable[[str], None] | None = None) -> RunSummary:
        started = datetime.now()
        stats = ScanStats()
        summary = RunSummary()

        def say(text: str) -> None:
            if progress:
                progress(text)

        mail_cfg = dict(self.cfg.get("mail") or {})
        mail_cfg["password"] = self._mail_password()
        mail_cfg["file_exts"] = self.cfg.get("parse", {}).get("file_exts") or ["xlsx", "xlsm", "xls"]
        mail_cfg["invoice_exts"] = (self.cfg.get("parse", {}).get("invoice_exts")
                                    or ["pdf", "ofd", "jpg", "jpeg", "png"])

        # 记录本轮新处理的附件，用于生成清单
        records: list[dict] = []
        bad_records: list[dict] = []
        invoice_records: list[dict] = []
        extra_order: list[str] = []
        seen_message_ids: set[str] = set()

        collector = ImapCollector(mail_cfg, self.log)
        reply_cfg = dict(self.cfg.get("autoreply") or {})
        replier = AutoReplier(reply_cfg, mail_cfg, self.ledger, self.log)
        replier.begin_run()
        if replier.enabled:
            self.log.info("自动回复已启用：附件收取成功后会给发件人回一封确认")
        self.log.stage("开始采集")
        self.log.info(f"时间窗：最近 {mail_cfg.get('lookback_days')} 天；上限 {mail_cfg.get('max_mails')} 封")

        def already_done(message_id: str, _: str = "") -> bool:
            return self.ledger.is_message_done(message_id)

        try:
            collector.connect(stop_check=self.stop_event.is_set)
            say("正在扫描邮件…")
            for item in collector.iter_mails(
                stop_check=self.stop_event.is_set,
                progress=say,
                skipped_check=already_done,
                stats=stats,
            ):
                if item.message_id in seen_message_ids:
                    continue
                seen_message_ids.add(item.message_id)
                saved = self._handle_mail(item, records, bad_records, extra_order,
                                          summary, stats, say, invoice_records)
                # 附件确实收到才回复；判断全在 AutoReplier 里，这里只管把结果记上
                if replier.enabled and saved > 0:
                    if replier.send(item, saved):
                        summary.replied_cnt += 1
        except Exception as exc:
            self.log.error(f"采集中断：{exc}")
            summary.status = "failed"
            summary.message = str(exc)
        finally:
            collector.close()

        # ---------------- 出清单 ----------------
        if records or bad_records or invoice_records:
            say("正在生成汇总清单…")
            try:
                path = write_report(
                    self.cfg["paths"]["out_dir"], records, bad_records,
                    self.ledger.recent_runs(30), self.log, extra_order,
                    invoice_records=invoice_records,
                )
                summary.excel_path = str(path)
            except Exception as exc:
                self.log.error(f"生成汇总清单失败：{exc}")
                summary.status = "partial"
                summary.message = f"生成清单失败：{exc}"

        # ---------------- 入库（可选） ----------------
        sql_cfg = dict(self.cfg.get("sqlserver") or {})
        if sql_cfg.get("enabled") and records:
            say("正在写入 SQL Server…")
            sql_cfg["password"] = self._sql_password()
            try:
                headers, matrix = self._records_to_matrix(records, extra_order)
                summary.sql_inserted = SqlServerSink(sql_cfg, self.log).import_records(headers, matrix)
            except SqlSinkError as exc:
                self.log.error(f"SQL Server 导入失败（采集与清单不受影响）：{exc}")
                summary.status = "partial"
                summary.message = f"入库失败：{exc}"

        # ---------------- 收尾 ----------------
        elapsed = (datetime.now() - started).total_seconds()
        summary.elapsed = elapsed
        summary.mail_scanned = stats.checked
        summary.mail_matched = stats.matched
        summary.bad_cnt = len(bad_records)
        summary.bad_records = bad_records
        summary.invoice_records = invoice_records
        if summary.status != "failed" and bad_records and summary.status == "ok":
            summary.status = "partial"

        self.ledger.add_run(
            started.strftime("%Y-%m-%d %H:%M:%S"),
            summary.mail_scanned, summary.new_attachments,
            summary.row_cnt, summary.bad_cnt,
            summary.status_cn, summary.message,
        )

        self.log.stage("本轮结束")
        self.log.info(
            f"扫描 {summary.mail_scanned} 封 / 命中 {summary.mail_matched} 封 / "
            f"新增附件 {summary.new_attachments} 个（其中发票 {summary.invoice_cnt} 个）/ "
            f"合并 {summary.row_cnt} 行 / 异常 {summary.bad_cnt} 个 / 耗时 {elapsed:.1f} 秒"
        )
        if summary.replied_cnt:
            self.log.ok(f"已自动回复 {summary.replied_cnt} 封「附件已收到」通知")
        if summary.excel_path:
            self.log.ok(f"清单文件：{summary.excel_path}")
        if stats.skipped_done:
            self.log.info(f"台账去重跳过 {stats.skipped_done} 封（已处理过）")
        return summary

    # ------------------------------------------------------------ 单封处理
    def _handle_mail(self, item: MailItem, records: list[dict], bad_records: list[dict],
                     extra_order: list[str], summary: RunSummary, stats: ScanStats,
                     say: Callable[[str], None],
                     invoice_records: list[dict] | None = None) -> int:
        """处理一封邮件，返回本轮成功归档的附件数（用于判断要不要自动回复）。"""
        supplier = guess_supplier(item.sender_name, item.sender_email)
        save_cnt = 0
        invoice_bucket = invoice_records if invoice_records is not None else []
        for att in item.attachments:
            if self.ledger.is_attach_done(att.sha256):
                self.log.info(f"附件内容重复，跳过：{att.file_name}")
                continue
            # 表格与发票分目录放：发票进 attach/发票/年/月，一眼能分开
            base_dir = self.cfg["paths"]["attach_dir"]
            if not att.is_excel:
                base_dir = str(Path(base_dir) / "发票")
            try:
                local_path = save_attachment(
                    att.data, base_dir,
                    att.file_name, item.date_str, self.log,
                )
            except Exception as exc:
                self.log.error(f"附件落盘失败：{att.file_name} → {exc}")
                bad_records.append({"file": att.file_name, "subject": item.subject,
                                    "sender": item.sender_email, "reason": f"落盘失败：{exc}", "headers": ""})
                continue

            save_cnt += 1
            summary.new_attachments += 1
            self.ledger.add_attach(att.sha256, item.message_id, att.file_name, str(local_path))
            self.log.info(f"已归档：{local_path.parent.name}/{local_path.name}")

            # ---------- 发票 / 凭证：只归档入清单，不做表格解析 ----------
            if not att.is_excel:
                summary.invoice_cnt += 1
                self.ledger.update_attach(att.sha256, "invoice", "", 0)
                invoice_bucket.append({
                    "供应商": supplier,
                    "发件人": item.sender_name or item.sender_email,
                    "发件邮箱": item.sender_email,
                    "邮件主题": item.subject,
                    "邮件接收时间": item.date_str,
                    "附件文件名": att.file_name,
                    "文件类型": att.ext.lstrip(".").upper(),
                    "大小(KB)": round(att.size / 1024, 1),
                    "归档路径": str(local_path),
                })
                self.log.ok(f"发票已归档：{att.file_name}（{att.size / 1024:.0f} KB）")
                continue

            say(f"正在解析 {att.file_name} …")
            try:
                result = parse_workbook(local_path, self.cfg.get("parse") or {}, self.log)
            except ExcelParseError as exc:
                self.ledger.update_attach(att.sha256, "bad", str(exc), 0)
                bad_records.append({
                    "file": att.file_name, "subject": item.subject,
                    "sender": item.sender_email, "reason": str(exc), "headers": "",
                })
                self._copy_to_dead(local_path)
                self.log.warning(f"解析失败：{att.file_name} → {exc}")
                continue
            except Exception as exc:
                self.ledger.update_attach(att.sha256, "bad", repr(exc), 0)
                bad_records.append({
                    "file": att.file_name, "subject": item.subject,
                    "sender": item.sender_email, "reason": repr(exc), "headers": "",
                })
                self._copy_to_dead(local_path)
                self.log.warning(f"解析异常：{att.file_name} → {exc}")
                continue

            for warn in result.warnings:
                self.log.warning(f"{att.file_name}：{warn}")

            for header in result.headers:
                if header not in extra_order:
                    extra_order.append(header)
            for row in result.rows:
                rec = {
                    "供应商": supplier,
                    "发件人": item.sender_name or item.sender_email,
                    "发件邮箱": item.sender_email,
                    "邮件主题": item.subject,
                    "邮件接收时间": item.date_str,
                    "附件文件名": att.file_name,
                    "归档路径": str(local_path),
                }
                for i, header in enumerate(result.headers):
                    rec[header] = row[i] if i < len(row) else ""
                records.append(rec)

            summary.row_cnt += len(result.rows)
            summary.parsed_ok += 1
            self.ledger.update_attach(att.sha256, "ok", "", len(result.rows))
            self.log.ok(f"解析成功：{att.file_name} → {len(result.rows)} 行"
                        f"（表头第 {result.header_row} 行 / 数据第 {result.data_start_row} 行起 / "
                        f"列 {result.col_start}-{result.col_end}）")

        if save_cnt:
            self.ledger.add_mail(item.message_id, item.subject, _sender_text(item),
                                 item.date_str, save_cnt, "ok")
        elif item.attachments:
            self.ledger.add_mail(item.message_id, item.subject, _sender_text(item),
                                 item.date_str, 0, "dup")
        return save_cnt

    def _copy_to_dead(self, path: Path) -> None:
        """解析失败的附件在 dead 目录留一份副本，归档原件保持不动。"""
        try:
            dead_dir = Path(self.cfg["paths"]["dead_dir"])
            dead_dir.mkdir(parents=True, exist_ok=True)
            target = dead_dir / path.name
            if not target.exists():
                shutil.copy2(path, target)
        except Exception as exc:
            self.log.warning(f"复制到异常目录失败：{exc}")

    # ------------------------------------------------------------ 重建清单
    def rebuild_from_archive(self, progress: Callable[[str], None] | None = None) -> RunSummary:
        """扫描归档目录全部 Excel，重新生成一张总清单（不连邮箱，用于补历史）。"""
        started = datetime.now()
        summary = RunSummary()
        base = Path(self.cfg["paths"]["attach_dir"])
        exts = {("." + e.lower().lstrip(".")) for e in
                (self.cfg.get("parse", {}).get("file_exts") or ["xlsx", "xlsm", "xls"])}
        files = [p for p in base.rglob("*") if p.is_file() and p.suffix.lower() in exts]
        self.log.stage("从归档目录重建清单")
        self.log.info(f"归档目录共找到 {len(files)} 个 Excel 文件")

        records: list[dict] = []
        bad_records: list[dict] = []
        invoice_records: list[dict] = []
        extra_order: list[str] = []
        # 发票目录（attach/发票/年/月）里的 PDF、OFD、图片一并登记进清单
        inv_exts = {("." + e.lower().lstrip(".")) for e in
                    (self.cfg.get("parse", {}).get("invoice_exts")
                     or ["pdf", "ofd", "jpg", "jpeg", "png"])}
        inv_dir = base / "发票"
        if inv_dir.exists():
            for path in sorted(inv_dir.rglob("*")):
                if not (path.is_file() and path.suffix.lower() in inv_exts):
                    continue
                info = self.ledger.lookup_attach(str(path)) or {}
                s_name, s_addr = parseaddr(info.get("sender") or "")
                invoice_records.append({
                    "供应商": guess_supplier(s_name, s_addr) if (s_name or s_addr) else "未关联邮件",
                    "发件人": s_name, "发件邮箱": s_addr,
                    "邮件主题": info.get("subject") or "（归档重建）",
                    "邮件接收时间": info.get("received_at") or "",
                    "附件文件名": path.name,
                    "文件类型": path.suffix.lstrip(".").upper(),
                    "大小(KB)": round(path.stat().st_size / 1024, 1),
                    "归档路径": str(path),
                })
        summary.invoice_cnt = len(invoice_records)
        for index, path in enumerate(sorted(files), start=1):
            if self.stop_event.is_set():
                self.log.warning("收到停止指令，已中断重建。")
                break
            if progress:
                progress(f"正在解析归档文件 {index}/{len(files)}：{path.name}")
            try:
                result = parse_workbook(path, self.cfg.get("parse") or {}, self.log)
            except Exception as exc:
                bad_records.append({"file": path.name, "subject": "", "sender": "",
                                    "reason": str(exc), "headers": ""})
                continue
            for header in result.headers:
                if header not in extra_order:
                    extra_order.append(header)
            # 从台账反查来源邮件，还原供应商与主题；查不到就诚实写「未关联邮件」，
            # 绝不拿归档目录的名字（2026 / 12）冒充供应商。
            info = self.ledger.lookup_attach(str(path)) or {}
            sender = info.get("sender") or ""
            s_name, s_addr = parseaddr(sender)
            supplier = guess_supplier(s_name, s_addr) if (s_name or s_addr) else "未关联邮件"
            for row in result.rows:
                rec = {
                    "供应商": supplier,
                    "发件人": s_name or sender,
                    "发件邮箱": s_addr,
                    "邮件主题": info.get("subject") or "（归档重建）",
                    "邮件接收时间": info.get("received_at") or "",
                    "附件文件名": path.name,
                    "归档路径": str(path),
                }
                for i, header in enumerate(result.headers):
                    rec[header] = row[i] if i < len(row) else ""
                records.append(rec)
            summary.parsed_ok += 1
            summary.new_attachments += 1

        if records or bad_records or invoice_records:
            try:
                out = write_report(self.cfg["paths"]["out_dir"], records, bad_records,
                                   self.ledger.recent_runs(30), self.log, extra_order,
                                   invoice_records=invoice_records)
                summary.excel_path = str(out)
            except Exception as exc:
                self.log.error(f"重建清单失败：{exc}")
                summary.status = "failed"
                summary.message = str(exc)
        summary.row_cnt = len(records)
        summary.bad_cnt = len(bad_records)
        summary.mail_scanned = len(files)
        summary.elapsed = (datetime.now() - started).total_seconds()
        if summary.status == "ok" and bad_records:
            summary.status = "partial"
        self.log.ok(f"重建完成：{len(records)} 行，异常 {len(bad_records)} 个")
        return summary

    # ------------------------------------------------------------ 辅助
    @staticmethod
    def _records_to_matrix(records: list[dict], extra_order: list[str]) -> tuple[list[str], list[list[str]]]:
        """把 dict 列表转成入库用的表头 + 二维文本矩阵。"""
        headers = list(BASE_COLUMNS)
        for key in extra_order:
            if key not in headers:
                headers.append(key)
        for rec in records:
            for key in rec.keys():
                if key not in headers:
                    headers.append(key)
        matrix = [[str(rec.get(h, "") if rec.get(h, "") is not None else "") for h in headers]
                  for rec in records]
        return headers, matrix

    def _mail_password(self) -> str:
        from config import decrypt_secret
        return decrypt_secret(self.cfg.get("mail", {}).get("password_enc", ""))

    def _sql_password(self) -> str:
        from config import decrypt_secret
        return decrypt_secret(self.cfg.get("sqlserver", {}).get("password_enc", ""))
