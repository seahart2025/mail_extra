# -*- coding: utf-8 -*-
"""tools/test_reply.py —— 自动回复的逻辑与防回环验证（不发真实邮件）"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import mail_reply  # noqa: E402
from mail_reply import AutoReplier  # noqa: E402
from mail_engine import MailItem  # noqa: E402

FAILS: list[str] = []
SENT: list = []


class Ledger:
    def __init__(self):
        self.ok_ids: set[str] = set()
        self.rows: list[tuple] = []

    def is_replied(self, mid):
        return mid in self.ok_ids

    def add_reply(self, mid, to, subject, status, error):
        self.rows.append((mid, to, subject, status, error))
        if status == "ok":
            self.ok_ids.add(mid)


class Log:
    def __init__(self):
        self.lines: list[str] = []

    def info(self, m): self.lines.append(str(m))

    def ok(self, m): self.lines.append(str(m))

    def warning(self, m): self.lines.append(str(m))

    def error(self, m): self.lines.append(str(m))

    def text(self): return " ｜ ".join(self.lines)


class FakeSMTP:
    def __init__(self, host, port, timeout=None, context=None):
        self.host = host
        self.port = port
        self.fail_next = False

    def login(self, user, password):
        if not user:
            raise RuntimeError("没给账号")

    def send_message(self, message):
        if FAILS_SEND:
            raise RuntimeError("SMTP 550 rejected")
        SENT.append(message)

    def quit(self):
        pass


FAILS_SEND = False


def check(cond: bool, label: str) -> None:
    print(("  [通过] " if cond else "  [失败] ") + label)
    if not cond:
        FAILS.append(label)


def item(mid="<m1@x>", email="wang@hl.com", subject="回复：12月提货通知单",
         auto_hint="", name="宁波恒力五金") -> MailItem:
    return MailItem(uid="1", message_id=mid, subject=subject, sender_name=name,
                    sender_email=email, date_str="2026-12-12 10:00:00", auto_hint=auto_hint)


def build(enabled=True, ledger=None, **over) -> AutoReplier:
    cfg = {"enabled": enabled, "use_mail_account": True, "smtp_host": "smtp.test",
           "smtp_port": 465, "smtp_ssl": True, "from_name": "采购部自动收件",
           "subject": "已自动收取：{主题}",
           "body": "您好：\n《{主题}》共 {附件数} 个附件已收取。\n供应商：{供应商}",
           "only_excel_success": True, "max_per_run": 50, "interval_seconds": 0}
    cfg.update(over)
    mail_cfg = {"user": "demo@example.com", "password": "Demo-Pass-2026"}
    return AutoReplier(cfg, mail_cfg, ledger or Ledger(), Log())


def main() -> int:
    mail_reply.smtplib.SMTP_SSL = FakeSMTP   # type: ignore[assignment]

    print("\n场景 1：不该回的一律不回")
    r = build(enabled=False)
    check(r.should_reply(item(), 1)[0] is False, "未启用时不回复")
    r = build()
    check(r.should_reply(item(), 0)[0] is False, "没收到附件不回复")
    check(r.should_reply(item(email="demo@example.com"), 1)[0] is False, "不回复自己")
    check(r.should_reply(item(email="noreply@hl.com"), 1)[0] is False, "不回复 noreply 机器号")
    check(r.should_reply(item(email="postmaster@hl.com"), 1)[0] is False, "不回复 postmaster")
    check(r.should_reply(item(subject="自动回复：12月提货通知单"), 1)[0] is False,
          "对方是自动回复时不再回（防回环）")
    check(r.should_reply(item(subject="Undeliverable: 退信"), 1)[0] is False, "退信不回复")
    check(r.should_reply(item(auto_hint="auto-replied"), 1)[0] is False,
          "头部标了 Auto-Submitted 的不回复")

    print("\n场景 2：该回的能回，且带对头部")
    SENT.clear()
    ledger = Ledger()
    r = build(ledger=ledger)
    ok, reason = r.should_reply(item(), 2)
    check(ok, f"正常回函应当回复（理由：{reason or '无'}）")
    check(r.send(item(), 2) is True, "发送成功")
    check(len(SENT) == 1, "确实发出了一封")
    message = SENT[0]
    check(message["To"] == "wang@hl.com", "收件人是发件人")
    check(message["Subject"] == "已自动收取：回复：12月提货通知单", "主题占位符已替换")
    check(message["Auto-Submitted"] == "auto-replied", "声明为自动回复（防对方再自动回）")
    check(message["X-Auto-Response-Suppress"] == "All", "带上抑制自动回复头")
    check(message["In-Reply-To"] == "<m1@x>", "带上原邮件 ID，便于对方归档")
    body = message.get_content()
    check("共 2 个附件" in body and "宁波恒力五金" in body, "正文占位符已替换（附件数/供应商）")
    check(ledger.is_replied("<m1@x>"), "台账记为已回复")

    print("\n场景 3：同一封只回一次")
    check(r.should_reply(item(), 2)[0] is False, "已回复过的邮件不再回")
    check(r.send(item(), 2) is False, "重复发送被拦下")
    check(len(SENT) == 1, "总发出仍为 1 封")

    print("\n场景 4：单轮上限")
    r2 = build(max_per_run=1)
    check(r2.send(item(mid="<m2@x>"), 1) is True, "第 1 封正常发出")
    ok2, why = r2.should_reply(item(mid="<m3@x>"), 1)
    check(ok2 is False and "上限" in why, f"第 2 封被上限拦住（{why}）")

    print("\n场景 5：发信失败不假装成功")
    global FAILS_SEND
    FAILS_SEND = True
    ledger3 = Ledger()
    r3 = build(ledger=ledger3)
    check(r3.send(item(), 1) is False, "SMTP 报错时返回失败")
    check(any(row[3] == "fail" for row in ledger3.rows), "台账记下了失败原因，方便排查")
    FAILS_SEND = False

    print("\n===== 结论 =====")
    if FAILS:
        print(f"共 {len(FAILS)} 项未通过：" + "；".join(FAILS))
        return 1
    print("全部通过：该回的回了，不该回的一封没回，防回环头齐全。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
