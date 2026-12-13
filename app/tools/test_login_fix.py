# -*- coding: utf-8 -*-
"""
test_login_fix.py —— 登录故障的离线验证

自带一个「假 IMAP 服务器」，完整复现两类真实故障：
  1. 口令尾部带换行 -> 服务器回 BAD Missing '"'（本机实测就是这么炸的）；
  2. 收件服务器填成网页地址 https://xxx:55000 -> 域名解析失败。
并验证：认证失败只试一次，不会连点三次把账号锁掉。

全程只连 127.0.0.1，不碰外网。
"""
import socket
import sys
import threading
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from mail_engine import ImapCollector, MailAuthError  # noqa: E402

LINES: list[bytes] = []
FAILS: list[str] = []


class FakeImap(threading.Thread):
    """最小可用的 IMAP4 应答机：只认 LOGIN / SELECT / SEARCH / LOGOUT。"""

    def __init__(self) -> None:
        super().__init__(daemon=True)
        self.srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self.srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        self.srv.bind(("127.0.0.1", 0))
        self.srv.listen(5)
        self.port = self.srv.getsockname()[1]

    def run(self) -> None:
        while True:
            try:
                conn, _ = self.srv.accept()
            except OSError:
                return
            threading.Thread(target=self._handle, args=(conn,), daemon=True).start()

    def _reply(self, f, text: str) -> None:
        f.write(text.encode() + b"\r\n")
        f.flush()

    def _handle(self, conn) -> None:
        f = conn.makefile("rwb")
        self._reply(f, "* OK FAKE IMAP4rev1 ready")
        while True:
            raw = f.readline()
            if not raw:
                break
            LINES.append(raw)
            body = raw.rstrip(b"\r\n")          # 只去行尾，残留的裸换行会被检出
            tag = body.split(b" ", 1)[0].decode(errors="ignore") or "a0"
            upper = body.upper()
            if b"\n" in body or b"\r" in body:
                self._reply(f, f'{tag} BAD Missing "\'"')   # 复现真实报错
                continue
            if b" LOGIN " in upper or upper.startswith(b"LOGIN"):
                if b"FAIL" in body:
                    self._reply(f, f"{tag} NO [AUTHENTICATIONFAILED] Invalid credentials")
                else:
                    self._reply(f, f"{tag} OK LOGIN completed")
            elif b"CAPABILITY" in upper:
                self._reply(f, "* CAPABILITY IMAP4rev1")
                self._reply(f, f"{tag} OK CAPABILITY completed")
            elif b"SELECT" in upper:
                self._reply(f, "* 3 EXISTS")
                self._reply(f, f"{tag} OK [READ-ONLY] SELECT completed")
            elif b"SEARCH" in upper:
                self._reply(f, "* SEARCH 1 2 3")
                self._reply(f, f"{tag} OK SEARCH completed")
            elif b"LOGOUT" in upper:
                self._reply(f, "* BYE")
                self._reply(f, f"{tag} OK LOGOUT completed")
                break
            else:
                self._reply(f, f"{tag} OK done")
        try:
            conn.close()
        except OSError:
            pass


class Logger:
    def __init__(self) -> None:
        self.lines: list[tuple[str, str]] = []

    def info(self, msg): self.lines.append(("INFO", str(msg)))

    def warning(self, msg): self.lines.append(("WARN", str(msg)))

    def error(self, msg): self.lines.append(("ERR", str(msg)))

    def ok(self, msg): self.lines.append(("OK", str(msg)))

    def text(self) -> str:
        return " ｜ ".join(m for _, m in self.lines)


def check(cond: bool, label: str) -> None:
    print(("  [通过] " if cond else "  [失败] ") + label)
    if not cond:
        FAILS.append(label)


def cfg(port: int, host: str, password: str) -> dict:
    return {"host": host, "port": port, "ssl": False, "verify_cert": False,
            "user": "demo@example.com\n", "password": password, "folder": "INBOX"}


def main() -> int:
    srv = FakeImap()
    srv.start()

    # ---------- 场景 1：口令与账号都带换行（本次真实故障） ----------
    print("\n场景 1：口令/账号尾部带换行 → 应自动清洗并登录成功")
    n0 = len(LINES)
    log = Logger()
    col = ImapCollector(cfg(srv.port, "127.0.0.1", "Demo-Pass-2026\n"), log)
    msg = col.test_connection()
    login_lines = [x for x in LINES[n0:] if b"LOGIN" in x.upper()]
    check("连接成功" in msg, f"登录成功（{msg}）")
    check(len(login_lines) == 1, f"LOGIN 只发一次（实发 {len(login_lines)} 次）")
    check(all(b"\n" not in x.rstrip(b"\r\n") and b"\r" not in x.rstrip(b"\r\n")
              for x in login_lines), "LOGIN 命令行里没有残留换行")
    check(b'"Demo-Pass-2026"' in (login_lines[0] if login_lines else b""), "口令按 IMAP 语法加了双引号")
    check("已自动清除" in log.text(), "日志明确提示了口令被清洗")

    # ---------- 场景 2：服务器填成网页地址 ----------
    print("\n场景 2：收件服务器填 https://127.0.0.1:端口/owa → 应剥壳后正常连接")
    log2 = Logger()
    col2 = ImapCollector(cfg(srv.port, f"http://127.0.0.1:{srv.port}/owa/", "Demo-Pass-2026"), log2)
    msg2 = col2.test_connection()
    check("连接成功" in msg2, f"网页地址被还原成主机名后连接成功（{msg2}）")
    check("已自动规范化" in log2.text(), "日志记录了一串规范化说明")

    # ---------- 场景 3：口令错误，只试一次 ----------
    print("\n场景 3：口令错误 → 应判定为认证失败、不重试")
    n1 = len(LINES)
    log3 = Logger()
    col3 = ImapCollector(cfg(srv.port, "127.0.0.1", "FAIL-2026"), log3)
    caught = None
    try:
        col3.test_connection()
    except MailAuthError as exc:
        caught = exc
    except Exception as exc:      # 不该走到这里
        caught = exc
    tries = len([x for x in LINES[n1:] if b"LOGIN" in x.upper()])
    check(isinstance(caught, MailAuthError), f"抛出认证类异常（{type(caught).__name__}）")
    check(tries == 1, f"只尝试登录 1 次，不连续试错（实试 {tries} 次）")
    check(caught is not None and "请逐项确认" in str(caught), "错误信息给出了可操作的排查步骤")
    check("已停止重试" in log3.text(), "日志说明为何不再重试")

    print("\n===== 结论 =====")
    if FAILS:
        print(f"共 {len(FAILS)} 项未通过：" + "；".join(FAILS))
        return 1
    print("全部通过：换行口令、网址误填、认证失败三条路径都按预期处理。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
