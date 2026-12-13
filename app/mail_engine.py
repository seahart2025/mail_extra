# -*- coding: utf-8 -*-
"""
mail_engine.py —— IMAP 邮件采集引擎

三条硬约束（踩过坑才守得住的）：
1. 只读：select(..., readonly=True)，并且取信用 BODY.PEEK[]，两者叠加邮件才保持未读；
2. 先取头再取全文：先用 BODY.PEEK[HEADER] 判断主题/发件人，命中才下载正文，几百封邮件也很快；
3. 中文名必须解码：附件名走 RFC2047 + RFC2231 双解码，否则落盘全是 =?GBK?B?... 乱码。

识别规则（三重与关系，任一不满足即跳过）：
- 发件人域名在白名单内（启用时）
- 主题包含关键词（启用时）
- 附件里确实有 Excel 文件
"""
from __future__ import annotations

import email
import hashlib
import imaplib
import re
import socket
import ssl
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from email.header import decode_header, make_header
from email.utils import parseaddr, parsedate_to_datetime
from typing import Callable, Iterator

from config import clean_text, normalize_host

EXCEL_EXTS = (".xlsx", ".xlsm", ".xls", ".xlsb", ".csv")
# 发票类：电子发票常见 PDF / OFD / 拍照或扫描的图片，只归档入清单，不做表格解析
INVOICE_EXTS = (".pdf", ".ofd", ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff")


class MailError(Exception):
    """邮件相关异常的基类。"""


class MailConnectionError(MailError):
    """连接 / 登录失败。"""


class MailAuthError(MailConnectionError):
    """账号或口令被服务器拒绝——重试无意义，且可能触发账号临时锁定。"""


class MailSearchError(MailError):
    """搜索或取信失败。"""


# ---------------------------------------------------------------------------
# 登录要素清洗与错误翻译
# ---------------------------------------------------------------------------
# 服务器「拒绝登录」时的典型措辞。命中即判定为认证失败，不再重试。
_AUTH_MARKERS = (
    "authenticationfailed", "authentication failed", "authenticate failed",
    "invalid credentials", "invalid login", "invalid user", "invalid username",
    "invalid password", "login failed", "login aborted", "authfail",
    "no such user", "unknown user", "user not found", "account disabled",
    "missing \"",              # 口令/账号里混了换行或引号，命令被切断
    "mismatch", "认证失败", "密码错误", "口令错误", "账号或密码",
)


def imap_quote(text: str) -> str:
    """按 IMAP 语法给参数加引号（反斜杠与引号转义）。"""
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


def explain_login_error(exc: Exception) -> tuple[str, bool]:
    """把底层异常翻译成用户能看懂的话。

    返回 (说明, 是否值得重试)。认证类错误一律不重试：连错三次很多邮箱会锁账号，
    宁可让用户去核对配置，也不能替他「自动多试几次」。
    """
    text = str(exc) or exc.__class__.__name__
    low = text.lower()

    if isinstance(exc, socket.gaierror) or "getaddrinfo" in low \
            or "name or service not known" in low or "nodename nor servname" in low:
        return ("服务器地址解析不了。请检查「收件服务器」是否填的是纯主机名"
                "（例如 imap.example.com），不要填 https:// 开头的网页地址，也不要带网页端口。", True)
    if isinstance(exc, TimeoutError) or "timed out" in low or "timeout" in low:
        return ("连接超时。请确认本机网络能访问该服务器，且端口没被防火墙或代理拦下。", True)
    if isinstance(exc, ssl.SSLError) or "certificate" in low or "ssl" in low:
        return ("SSL/TLS 握手失败。这类企业邮箱通常要取消「校验服务器证书」的勾选，"
                "并确认端口与加密方式配套（SSL 用 993，明文 STARTTLS 用 143）。", True)
    if isinstance(exc, ConnectionRefusedError) or "refused" in low:
        return ("服务器拒绝建立连接（端口没开放或被防火墙拦了）。请核对端口号。", True)
    if any(marker in low for marker in _AUTH_MARKERS):
        return ("邮箱服务器拒绝了账号或口令（原文：" + text + "）。请逐项确认：\n"
                "① 该邮箱是否已开通 IMAP 服务（企业邮箱常需 IT 单独开通）；\n"
                "② 账号要填完整邮箱地址，不要只填 @ 前面那段；\n"
                "③ 口令首尾不要带空格、换行，也不要带英文引号；\n"
                "④ 部分邮箱要用「客户端专用密码 / 授权码」，而不是网页登录密码。", False)
    return (f"{exc.__class__.__name__}：{text}", True)


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------
@dataclass
class MailAttachment:
    file_name: str          # 已解码的文件名
    data: bytes             # 原始字节
    sha256: str             # 内容指纹（全套）
    ext: str                # 小写扩展名，含点

    @property
    def sha16(self) -> str:
        return self.sha256[:16]

    @property
    def size(self) -> int:
        return len(self.data)

    @property
    def is_excel(self) -> bool:
        """表格类附件（要解析）；其余按发票处理（只归档入清单）。"""
        return self.ext in EXCEL_EXTS

    @property
    def kind_text(self) -> str:
        return "Excel 表格" if self.is_excel else "发票/凭证"


@dataclass
class MailItem:
    uid: str
    message_id: str
    subject: str
    sender_name: str
    sender_email: str
    date_str: str                                  # 本地时间文本
    attachments: list[MailAttachment] = field(default_factory=list)
    auto_hint: str = ""                            # 自动回复/退信类的头部标记，回复前用来避坑


@dataclass
class ScanStats:
    """单轮扫描的过程统计，写进运行日志用。"""
    total_in_window: int = 0       # 时间窗内邮件总数
    checked: int = 0               # 实际检查的封数
    matched: int = 0               # 命中过滤条件的封数
    skipped_domain: int = 0
    skipped_subject: int = 0
    skipped_no_excel: int = 0
    skipped_done: int = 0          # 台账里已处理过
    attachments: int = 0


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------
def decode_mime_text(value: str | None) -> str:
    """RFC2047 编码串解码，如 =?GBK?B?...?= → 中文。失败则原样返回。"""
    if not value:
        return ""
    try:
        return str(make_header(decode_header(value))).strip()
    except Exception:
        return str(value).strip()


def safe_file_name(name: str, fallback: str = "attachment") -> str:
    """清洗文件名：去路径分隔符、去非法字符、控制长度，保证落盘不报错。"""
    name = decode_mime_text(name)
    name = (name or "").replace("\\", "_").replace("/", "_")
    name = re.sub(r'[<>:"|?*\x00-\x1f]', "_", name)
    name = name.strip(" .")
    if not name:
        name = fallback
    stem, dot, ext = name.rpartition(".")
    if not dot:                       # 没有扩展名
        stem, ext = name, ""
        return stem[:110]
    if len(stem) > 110:
        stem = stem[:110]
    return f"{stem}.{ext}"


def imap_utf7_encode(text: str) -> str:
    """IMAP 文件夹名的 modified UTF-7 编码（RFC 3501），支持中文文件夹。"""
    if not text:
        return ""
    result: list[str] = []
    buf: list[str] = []

    def flush() -> None:
        if not buf:
            return
        import base64 as _b64
        raw = "".join(buf).encode("utf-16-be")
        encoded = _b64.b64encode(raw).decode("ascii").rstrip("=").replace("/", ",")
        result.append("&" + encoded + "-")
        buf.clear()

    for ch in text:
        if ch == "&":
            flush()
            result.append("&-")
        elif 0x20 <= ord(ch) <= 0x7E:
            flush()
            result.append(ch)
        else:
            buf.append(ch)
    flush()
    return "".join(result)


def quote_folder(folder: str) -> str:
    """INBOX 不加引号，其他（含中文/空格）加引号并做 UTF-7 编码。"""
    folder = (folder or "INBOX").strip()
    if folder.upper() == "INBOX":
        return "INBOX"
    if folder.startswith('"') and folder.endswith('"'):
        return folder
    return '"' + imap_utf7_encode(folder).replace('"', '\\"') + '"'


def _first_literal(data) -> bytes:
    """从 imaplib fetch 返回值里取出第一段字面量（正文/头）。"""
    if not data:
        return b""
    for item in data:
        if isinstance(item, tuple) and len(item) >= 2 and isinstance(item[1], (bytes, bytearray)):
            return bytes(item[1])
    return b""


def _local_time_text(date_header: str | None) -> str:
    """邮件 Date 头转本地时间文本，解析失败则返回空串。"""
    if not date_header:
        return ""
    try:
        dt = parsedate_to_datetime(date_header)
        if dt is None:
            return ""
        if dt.tzinfo is not None:
            dt = dt.astimezone().replace(tzinfo=None)
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return date_header.strip()


def message_key(msg: email.message.Message, uid: str) -> str:
    """取 Message-ID；缺失时用「UID + 日期 + 主题」兜底成伪 ID，保证去重可用。"""
    mid = (msg.get("Message-ID") or "").strip()
    if mid:
        return mid
    seed = f"{uid}|{msg.get('Date','')}|{msg.get('Subject','')}"
    return "NOID-" + hashlib.sha1(seed.encode("utf-8", "ignore")).hexdigest()[:32]


# ---------------------------------------------------------------------------
# 采集器
# ---------------------------------------------------------------------------
class ImapCollector:
    def __init__(self, mail_cfg: dict, logger):
        self.cfg = mail_cfg or {}
        self.log = logger
        self.conn: imaplib.IMAP4 | None = None

    # ------------------------------------------------------------ 连接
    def connect(self, stop_check: Callable[[], bool] | None = None) -> None:
        # 1）先清洗：口令里一个换行就能让整条 LOGIN 命令失效，必须先抹掉
        raw_host = self.cfg.get("host") or ""
        host, port_hint, host_hint = normalize_host(raw_host)
        port = int(self.cfg.get("port") or 993)
        user = clean_text(self.cfg.get("user"))
        raw_pwd = self.cfg.get("password") or ""
        password = clean_text(raw_pwd)
        folder = clean_text(self.cfg.get("folder")) or "INBOX"

        if not host:
            raise MailConnectionError("未配置收件服务器地址，请先在「邮箱配置」页填写（例如 imap.example.com）。")
        if not user:
            raise MailConnectionError("未配置邮箱账号，请先在「邮箱配置」页填写完整邮箱地址。")
        if not password:
            raise MailConnectionError("未配置邮箱口令，请先在「邮箱配置」页填写。")

        if host_hint:
            self.log.info(f"服务器地址已自动规范化：{clean_text(raw_host)} → {host}（{host_hint}）")
        if port_hint and port_hint != port:
            self.log.info(f"地址里带有端口 {port_hint}，本次按该端口连接")
            port = port_hint
        if clean_text(raw_pwd) != str(raw_pwd):
            self.log.warning("口令中含换行/空白/不可见字符，已自动清除——这类字符会让 IMAP 登录直接失败")

        use_ssl = bool(self.cfg.get("ssl", True))
        delays = [3, 8]                      # 只有网络类故障才值得等一等
        attempts = len(delays) + 1
        last_error: Exception | None = None

        for attempt in range(attempts):
            if stop_check and stop_check():
                raise MailConnectionError("已按用户要求停止连接。")
            try:
                if use_ssl:
                    context = ssl.create_default_context()
                    if not self.cfg.get("verify_cert", False):
                        # 内网邮箱常见自签证书，「接受所有证书」按配置关闭校验
                        context.check_hostname = False
                        context.verify_mode = ssl.CERT_NONE
                    self.log.info(f"正在连接 {host}:{port}（SSL/TLS）…第 {attempt + 1} 次")
                    self.conn = imaplib.IMAP4_SSL(host, port, ssl_context=context, timeout=45)
                else:
                    self.log.info(f"正在连接 {host}:{port}（明文，未启用 SSL）…第 {attempt + 1} 次")
                    self.conn = imaplib.IMAP4(host, port, timeout=45)
                # 账号也加引号：个别服务器对未加引号的 @ 号处理不一致
                self.conn.login(imap_quote(user), password)
                self.log.ok(f"邮箱登录成功：{user}｜文件夹：{folder}")
                return
            except Exception as exc:
                reason, retryable = explain_login_error(exc)
                first_line = reason.splitlines()[0]
                self.log.warning(f"连接失败（第 {attempt + 1}/{attempts} 次）：{first_line}")
                last_error = (MailAuthError if not retryable else MailConnectionError)(reason)
                try:
                    if self.conn:
                        self.conn.logout()
                except Exception:
                    pass
                self.conn = None
                if not retryable:
                    self.log.error("此类错误重试也过不去，已停止重试，避免连续失败把账号锁住。")
                    raise last_error from exc
                if attempt < attempts - 1:
                    delay = delays[attempt]
                    self.log.info(f"{delay} 秒后重试…")
                    for _ in range(delay * 10):        # 拆成 0.1 秒一格，方便随时叫停
                        if stop_check and stop_check():
                            raise MailConnectionError("已按用户要求停止连接。")
                        time.sleep(0.1)
        raise last_error or MailConnectionError("邮箱连接失败。")

    def close(self) -> None:
        if not self.conn:
            return
        try:
            try:
                self.conn.close()
            except Exception:
                pass
            self.conn.logout()
        except Exception:
            pass
        finally:
            self.conn = None

    def test_connection(self) -> str:
        """测试连接并返回一句结果描述，供界面弹提示。"""
        self.connect()
        folder = clean_text(self.cfg.get("folder")) or "INBOX"
        try:
            typ, data = self.conn.select(quote_folder(folder), readonly=True)
            if typ != "OK":
                raise MailConnectionError(f"登录成功，但打不开文件夹「{folder}」：{data}")
            typ, nums = self.conn.search(None, "ALL")
            total = len(nums[0].split()) if typ == "OK" and nums and nums[0] else 0
            return f"连接成功，文件夹「{folder}」共 {total} 封邮件。"
        finally:
            self.close()

    # ------------------------------------------------------------ 过滤
    def _in_domain_whitelist(self, sender_email: str) -> bool:
        if not self.cfg.get("use_domain_filter"):
            return True
        domains = [d.lower().lstrip("@") for d in
                   re.split(r"[,，;、\s]+", self.cfg.get("supplier_domains") or "") if d.strip()]
        if not domains:
            return True          # 勾了但没填，视为不限制，避免全被拦掉
        addr = (sender_email or "").lower()
        domain = addr.split("@")[-1] if "@" in addr else ""
        return any(domain == d or domain.endswith("." + d) for d in domains)

    def _match_subject(self, subject: str) -> bool:
        if not self.cfg.get("use_subject_filter"):
            return True
        keywords = [k for k in re.split(r"[,，;、\s]+", self.cfg.get("subject_keywords") or "") if k]
        if not keywords:
            return True
        text = subject or ""
        return any(k in text for k in keywords)

    # ------------------------------------------------------------ 采集
    def iter_mails(self,
                   stop_check: Callable[[], bool] | None = None,
                   progress: Callable[[str], None] | None = None,
                   skipped_check: Callable[[str, str], bool] | None = None,
                   stats: ScanStats | None = None) -> Iterator[MailItem]:
        """按时间窗逐封产出命中的邮件。

        stop_check      返回 True 时提前结束（界面点「停止」）
        progress        更新界面状态文字的回调
        skipped_check   (message_id, "") -> bool，台账判重用
        """
        if not self.conn:
            raise MailConnectionError("尚未连接邮箱。")
        stats = stats or ScanStats()
        folder = quote_folder(self.cfg.get("folder") or "INBOX")
        days = max(1, int(self.cfg.get("lookback_days") or 3))
        limit = max(1, int(self.cfg.get("max_mails") or 300))
        max_bytes = int(float(self.cfg.get("max_attach_mb") or 50) * 1024 * 1024)

        typ, _ = self.conn.select(folder, readonly=True)   # readonly=True → EXAMINE，不改已读状态
        if typ != "OK":
            raise MailSearchError(f"无法以只读方式打开文件夹：{folder}")

        since = (datetime.now() - timedelta(days=days)).strftime("%d-%b-%Y")
        typ, data = self.conn.uid("SEARCH", None, f"(SINCE {since})")
        if typ != "OK":
            raise MailSearchError(f"搜索邮件失败：{data}")
        uid_list = data[0].split() if data and data[0] else []
        stats.total_in_window = len(uid_list)
        self.log.info(f"时间窗 SINCE {since}：共 {len(uid_list)} 封邮件，上限处理 {limit} 封")

        # 从最新往回处理，超出上限时优先保证近期邮件
        targets = list(reversed(uid_list))[:limit]
        for index, uid_bytes in enumerate(targets, start=1):
            if stop_check and stop_check():
                self.log.warning("收到停止指令，本轮提前结束。")
                break
            uid = uid_bytes.decode("ascii", "ignore")
            if progress:
                progress(f"正在检查第 {index}/{len(targets)} 封…")
            try:
                head_raw = self._fetch(uid, "(BODY.PEEK[HEADER.FIELDS (SUBJECT FROM DATE MESSAGE-ID)])")
                if not head_raw:
                    continue
                head = email.message_from_bytes(head_raw)
                subject = decode_mime_text(head.get("Subject"))
                sender_name, sender_email = parseaddr(head.get("From") or "")
                sender_name = decode_mime_text(sender_name)
                stats.checked += 1

                mid = message_key(head, uid)
                if skipped_check and skipped_check(mid, ""):
                    stats.skipped_done += 1
                    self.log.info(f"跳过（台账已处理）：{subject[:40]}")
                    continue
                if not self._in_domain_whitelist(sender_email):
                    stats.skipped_domain += 1
                    continue
                if not self._match_subject(subject):
                    stats.skipped_subject += 1
                    continue

                full_raw = self._fetch(uid, "(BODY.PEEK[])")      # PEEK 保证不置已读
                if not full_raw:
                    self.log.warning(f"取信失败（正文为空）：{subject[:40]}")
                    continue
                msg = email.message_from_bytes(full_raw)
                attachments = self._extract_attachments(msg, max_bytes)
                if not attachments:
                    stats.skipped_no_excel += 1
                    continue

                item = MailItem(
                    uid=uid,
                    message_id=message_key(msg, uid),
                    subject=decode_mime_text(msg.get("Subject")) or subject,
                    sender_name=decode_mime_text(parseaddr(msg.get("From") or "")[0]),
                    sender_email=parseaddr(msg.get("From") or "")[1],
                    date_str=_local_time_text(msg.get("Date")),
                    attachments=attachments,
                    auto_hint=" ".join(str(msg.get(h) or "") for h in
                                       ("Auto-Submitted", "Precedence", "X-Autoreply",
                                        "X-Autorespond", "Return-Path")).strip(),
                )
                stats.matched += 1
                stats.attachments += len(attachments)
                self.log.ok(f"命中：{item.subject[:40]}（{len(attachments)} 个 Excel 附件）")
                yield item
            except Exception as exc:
                # 单封失败不中断整批，记一笔继续
                self.log.warning(f"第 {index} 封处理异常，已跳过：{exc}")
                continue

    def _fetch(self, uid: str, section: str) -> bytes:
        typ, data = self.conn.uid("FETCH", uid, section)
        if typ != "OK":
            return b""
        return _first_literal(data)

    # ------------------------------------------------------------ 附件
    def _extract_attachments(self, msg: email.message.Message, max_bytes: int) -> list[MailAttachment]:
        """取出 Excel 表格与发票类附件。

        两类附件都收：表格要解析成数据行，发票（PDF/OFD/图片）只归档并进清单，
        由人工或后续定制做发票号码识别。
        """
        excel_exts = {("." + e.lower().lstrip(".")) for e in
                      (self.cfg.get("file_exts") or ["xlsx", "xlsm", "xls"])}
        invoice_exts = {("." + e.lower().lstrip(".")) for e in
                        (self.cfg.get("invoice_exts") or ["pdf", "ofd", "jpg", "jpeg", "png"])}
        exts = excel_exts | invoice_exts | set(EXCEL_EXTS) | set(INVOICE_EXTS)
        result: list[MailAttachment] = []
        for part in msg.walk():
            if part.get_content_maintype() == "multipart":
                continue
            raw_name = part.get_filename()
            if not raw_name:
                continue
            file_name = safe_file_name(raw_name)
            ext = ("." + file_name.rsplit(".", 1)[-1].lower()) if "." in file_name else ""
            if ext not in exts:
                continue
            try:
                payload = part.get_payload(decode=True) or b""
            except Exception:
                continue
            if not payload:
                continue
            if len(payload) > max_bytes:
                self.log.warning(f"附件超过上限，已跳过：{file_name}（{len(payload) / 1048576:.1f}MB）")
                continue
            result.append(MailAttachment(
                file_name=file_name,
                data=payload,
                sha256=hashlib.sha256(payload).hexdigest(),
                ext=ext,
            ))
        return result
