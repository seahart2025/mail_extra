# -*- coding: utf-8 -*-
"""
mail_reply.py —— 附件收取成功后的自动回复

先立规矩再发信（这些不是可选项，是防事故的底线）：
1. 只回复「确实收到并归档了附件」的邮件；没附件、附件全失败都不回；
2. 不回复自己，也不回复 no-reply / postmaster / mailer-daemon 这类地址；
3. 对方本身是自动回复或退信（Auto-Submitted、Precedence: bulk/auto_reply）也不回，
   否则两台机器会互相回个没完，一上午能刷出几千封；
4. 台账按 message_id 记账，同一封邮件只回一次，重复跑也不会重复发；
5. 单轮有条数上限，封与封之间留间隔，别把企业发信服务器打急。

回复内容里的占位符：{主题} {供应商} {发件人} {日期} {附件数}
"""
from __future__ import annotations

import smtplib
import ssl
import time
from email.message import EmailMessage
from email.utils import formataddr

from config import clean_text, decrypt_secret

# 这些地址一看就是机器号，回了也没人看，还可能触发对方系统的防循环策略
_BLOCK_ADDR = ("noreply", "no-reply", "no_reply", "donotreply", "do-not-reply",
               "postmaster", "mailer-daemon", "mailerdaemon", "bounce", "returns",
               "abuse@", "root@")
# 主题里出现这些字样，说明对方发的是自动回复或退信
_BLOCK_SUBJECT = ("自动回复", "自动答复", "自动回覆", "自动回信", "退信", "退件",
                  "undeliverable", "delivery status", "delivery failure",
                  "auto-reply", "autoreply", "auto reply", "out of office",
                  "邮件已收到", "已自动收取", "自动通知")


class ReplyError(Exception):
    """发信失败。"""


class AutoReplier:
    """按配置给对方回一封「已收到」的通知。"""

    def __init__(self, cfg: dict, mail_cfg: dict, ledger=None, logger=None):
        self.cfg = cfg or {}
        self.mail_cfg = mail_cfg or {}
        self.ledger = ledger
        self.log = logger
        self.sent_this_run = 0

    # ------------------------------------------------------------ 配置
    @property
    def enabled(self) -> bool:
        return bool(self.cfg.get("enabled"))

    def begin_run(self) -> None:
        self.sent_this_run = 0

    def _max_per_run(self) -> int:
        try:
            return max(1, min(500, int(self.cfg.get("max_per_run") or 50)))
        except Exception:
            return 50

    def _interval(self) -> float:
        try:
            return max(0.0, min(30.0, float(self.cfg.get("interval_seconds") or 0)))
        except Exception:
            return 0.0

    def _smtp_account(self) -> tuple[str, str]:
        """发信账号：优先专用 SMTP 账号，否则复用收件账号与口令。"""
        if self.cfg.get("use_mail_account", True):
            user = clean_text(self.mail_cfg.get("user"))
            password = self.mail_cfg.get("password") or ""
        else:
            user = clean_text(self.cfg.get("smtp_user")) or clean_text(self.mail_cfg.get("user"))
            password = decrypt_secret(self.cfg.get("smtp_password_enc", ""))
        return user, password

    # ------------------------------------------------------------ 判据
    def should_reply(self, item, saved_count: int) -> tuple[bool, str]:
        """要不要回这封。返回 (是否回复, 不回复的理由)。"""
        if not self.enabled:
            return False, "未启用自动回复"
        if self.cfg.get("only_excel_success", True):
            if saved_count <= 0:
                return False, "本轮没有成功收取到附件"
        else:
            if saved_count <= 0:
                return False, "本轮没有附件可确认"

        addr = clean_text(item.sender_email).lower()
        if not addr or "@" not in addr:
            return False, "发件人地址无效"

        if self.cfg.get("skip_self", True):
            own = clean_text(self.mail_cfg.get("user")).lower()
            if own and addr == own:
                return False, "发件人就是本采集账号"

        if any(bad in addr for bad in _BLOCK_ADDR):
            return False, f"发件人像机器号（{addr}），不回复"

        if self.cfg.get("skip_auto", True):
            hint = (item.auto_hint or "").lower()
            if any(k in hint for k in ("auto-replied", "auto_reply", "autoreply", "bulk", "junk")):
                return False, "对方邮件本身是自动回复/批量投递"
            subject_low = (item.subject or "").lower()
            if any(k in subject_low for k in _BLOCK_SUBJECT):
                return False, "主题像自动回复或退信，跳过"

        if self.ledger is not None and self.ledger.is_replied(item.message_id):
            return False, "这封邮件已经回复过"

        if self.sent_this_run >= self._max_per_run():
            return False, f"本轮回复已达上限 {self._max_per_run()} 封"

        return True, ""

    # ------------------------------------------------------------ 内容
    def render_subject(self, item, saved_count: int) -> str:
        return self._render(self.cfg.get("subject") or "已自动收取：{主题}", item, saved_count).strip()

    def render_body(self, item, saved_count: int) -> str:
        return self._render(self.cfg.get("body") or "", item, saved_count)

    def _render(self, template: str, item, saved_count: int) -> str:
        text = str(template or "")
        values = {
            "{主题}": item.subject or "（无主题）",
            "{供应商}": item.sender_name or item.sender_email or "",
            "{发件人}": item.sender_name or "",
            "{日期}": item.date_str or "",
            "{附件数}": str(saved_count),
        }
        for key, value in values.items():
            text = text.replace(key, value)
        return text

    # ------------------------------------------------------------ 发信
    def _connect(self) -> smtplib.SMTP:
        host = clean_text(self.cfg.get("smtp_host")) or "smtp.example.com"
        port = int(self.cfg.get("smtp_port") or 465)
        use_ssl = bool(self.cfg.get("smtp_ssl", True))
        if use_ssl:
            context = ssl.create_default_context()
            context.check_hostname = False
            context.verify_mode = ssl.CERT_NONE      # 企业内网常见自签证书
            server: smtplib.SMTP = smtplib.SMTP_SSL(host, port, timeout=30, context=context)
        else:
            server = smtplib.SMTP(host, port, timeout=30)
            try:
                server.starttls(context=ssl.create_default_context())
            except smtplib.SMTPException as exc:
                self._say(f"STARTTLS 不可用，继续明文发送：{exc}", "warning")
        user, password = self._smtp_account()
        if user and password:
            server.login(user, password)
        return server

    def send(self, item, saved_count: int) -> bool:
        """给这封邮件的发件人回一封确认。返回是否成功。"""
        ok, reason = self.should_reply(item, saved_count)
        if not ok:
            if reason:
                self._say(f"不回复「{(item.subject or '')[:24]}」：{reason}")
            return False

        user, _ = self._smtp_account()
        to_addr = clean_text(item.sender_email)
        subject = self.render_subject(item, saved_count)
        body = self.render_body(item, saved_count)

        message = EmailMessage()
        message["From"] = formataddr((clean_text(self.cfg.get("from_name")) or "自动收件", user))
        message["To"] = to_addr
        message["Subject"] = subject
        # 明确声明这是自动回复：规范的收信端看到这个头会抑制再次自动回复，防回环
        message["Auto-Submitted"] = "auto-replied"
        message["X-Auto-Response-Suppress"] = "All"
        if item.message_id:
            message["In-Reply-To"] = item.message_id
            message["References"] = item.message_id
        message.set_content(body)

        try:
            server = self._connect()
            try:
                server.send_message(message)
            finally:
                try:
                    server.quit()
                except Exception:
                    pass
        except Exception as exc:
            self._record(item, to_addr, subject, "fail", str(exc))
            self._say(f"自动回复失败：{to_addr} → {exc}", "error")
            return False

        self.sent_this_run += 1
        self._record(item, to_addr, subject, "ok", "")
        self._say(f"已自动回复：{to_addr}｜{subject[:30]}", "ok")
        delay = self._interval()
        if delay:
            time.sleep(delay)
        return True

    def send_test(self, to_addr: str) -> str:
        """发一封测试信，验证 SMTP 配置是否通。"""
        user, _ = self._smtp_account()
        if not to_addr:
            raise ReplyError("未指定收件地址")
        message = EmailMessage()
        message["From"] = formataddr((clean_text(self.cfg.get("from_name")) or "自动收件", user))
        message["To"] = to_addr
        message["Subject"] = "自动回复功能测试"
        message["Auto-Submitted"] = "auto-replied"
        message.set_content(
            "这是一封测试邮件，用于验证自动回复的发信配置是否可用。\n\n"
            "收到本信说明 SMTP 服务器、账号与口令都正常，可以启用「附件收取后自动回复」了。\n"
        )
        try:
            server = self._connect()
            try:
                server.send_message(message)
            finally:
                try:
                    server.quit()
                except Exception:
                    pass
        except Exception as exc:
            raise ReplyError(str(exc)) from exc
        return f"测试邮件已发送到 {to_addr}，请到该邮箱确认是否收到。"

    # ------------------------------------------------------------ 记账
    def _record(self, item, to_addr: str, subject: str, status: str, error: str) -> None:
        if self.ledger is None:
            return
        try:
            self.ledger.add_reply(item.message_id, to_addr, subject, status, error)
        except Exception as exc:
            self._say(f"回复记录写入台账失败：{exc}", "warning")

    def _say(self, text: str, level: str = "info") -> None:
        if not self.log:
            return
        getattr(self.log, level, self.log.info)(text)
