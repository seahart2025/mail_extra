# -*- coding: utf-8 -*-
"""
config.py —— 程序元信息、默认配置、配置读写

设计说明：
1. 程序名 / 开发单位 / 服务电话 全部集中在本文件，界面上直接引用，避免多处硬编码；
2. 所有可变参数（邮箱、采集规则、目录、SQL Server）统一存 data/config.json，
   换账号 / 换目录只改配置不改代码；
3. 密码不落明文：本地用「固定密钥 XOR + Base64」混淆后保存（配置项 password_enc）。
   注意：这是防肩窥级别，不是密码学级别的加密，正式环境建议由 IT 统一管理运行机权限。
"""
from __future__ import annotations

import base64
import copy
import json
import re
import sys
from pathlib import Path
from typing import Any

# ----------------------------------------------------------------------------
# 一、程序元信息（界面标题栏、页脚、关于信息均取此处）
# ----------------------------------------------------------------------------
APP_NAME = "厦门高士达自动邮件信息采集工具"
APP_NAME_EN = "Automated Mail Collector"      # 精准英文名：把邮箱里的表格汇成一张表
APP_NAME_EN_SHORT = "AutomatedMailCollector"  # 简称，用于图标、文件命名
APP_TAGLINE_EN = "Turn supplier mailboxes into one clean workbook"
APP_VERSION = "2026年12月版"
APP_BUILD = "20261213"               # 内部版本序号，供「检查更新」比较大小
APP_SUBTITLE = "邮件附件与发票自动采集 · 归档 · 汇总"
VENDOR_NAME = "厦门高士达技术咨询有限公司"
DEVELOPER = "刘凌峰"
SERVICE_TEL = "0592-2967000"
TECH_WECHAT = "18905920174"          # 技术支持微信（同号）
WEBSITE = "ai.excelyun.cn"           # 官方网站
SITE_PATH = "/mail_extra"            # 站点部署在主机下的这个子目录
# 服务器目前只绑了 80 端口，443 没有监听。所以站内地址一律用 http 拼，
# 用 https 会一直等到超时——这正是「检查更新取不到版本清单」的真因。
SITE_BASE = "http://ai.excelyun.cn" + SITE_PATH
WEBSITE_URL = SITE_BASE + "/index.html"

# 版本清单：先走 http（秒回），再试 https（将来服务器装了证书就能自动切过去）
UPDATE_URLS = (
    SITE_BASE + "/update/mail_collector.json",
    "https://ai.excelyun.cn" + SITE_PATH + "/update/mail_collector.json",
)
UPDATE_URL = UPDATE_URLS[0]


def site_url(path: str = "") -> str:
    """把站内相对路径拼成完整可访问地址，如 site_url("download.asp")。"""
    if not path:
        return SITE_BASE + "/"
    if path.startswith(("http://", "https://")):
        # 清单里可能写着 https，但服务器没有证书；同域的一律拉回 http。
        # 路径比较不区分大小写：IIS 本身也不区分，清单里写成 mail_Extra 也能认。
        low = path.lower()
        for prefix in ("https://ai.excelyun.cn", "http://ai.excelyun.cn"):
            if low.startswith(prefix):
                rest = path[len(prefix):]
                if rest.lower().startswith(SITE_PATH):
                    return SITE_BASE + rest[len(SITE_PATH):]
                return SITE_BASE + "/" + rest.lstrip("/")
        return path
    if path.startswith(SITE_PATH.lstrip("/")):
        return SITE_BASE + "/" + path[len(SITE_PATH.lstrip("/")):].lstrip("/")
    return SITE_BASE + "/" + path.lstrip("/")

# ----------------------------------------------------------------------------
# 二、路径基准（全部相对程序所在目录，拷走整个文件夹即可运行）
# ----------------------------------------------------------------------------
# PyInstaller 打包后 __file__ 指向临时解压目录（路径每次不同，退出就删）。
# 数据目录必须跟着 exe 走，否则配置、台账、归档附件会写进临时目录，一关程序全没了。
if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
CONFIG_FILE = DATA_DIR / "config.json"
LEDGER_FILE = DATA_DIR / "ledger.db"


def _p(name: str) -> str:
    """返回程序目录下的绝对路径，统一用正斜杠，避免 JSON 转义烦恼。"""
    return (BASE_DIR / name).as_posix()


# ----------------------------------------------------------------------------
# 三、默认配置
# ----------------------------------------------------------------------------
DEFAULT_CONFIG: dict[str, Any] = {
    "app": {
        "config_version": 1,
    },
    # ---------------- 邮箱连接与过滤 ----------------
    "mail": {
        "host": "",                  # IMAP 服务器，如 imap.example.com
        "port": 993,
        "ssl": True,
        "verify_cert": False,        # 内网自签证书常需要关闭校验
        "user": "",                  # 采集账号
        "password_enc": "",          # 混淆后的口令，见 encrypt_secret()
        "folder": "INBOX",           # 采集文件夹
        "lookback_days": 3,          # 每次回看天数（重叠窗口，宁多抓不漏抓）
        "max_mails": 300,            # 单轮最多处理封数，防止首次运行过久
        "use_domain_filter": False,  # 是否启用发件域名白名单
        "supplier_domains": "",      # 逗号分隔，如 adhr.com.cn,abc.com
        "use_subject_filter": False, # 是否启用主题关键词过滤
        "subject_keywords": "",      # 逗号分隔，如 回复,交期,提货
        "max_attach_mb": 50,         # 单个附件大小上限（MB）
    },
    # ---------------- Excel 附件解析规则 ----------------
    "parse": {
        "mode": "auto",              # auto=自动探测表头；manual=按指定行号
        "header_row": 1,             # 表头所在行号（1 起，手动模式生效）
        "data_start_row": 2,         # 数据起始行号（1 起，手动模式生效）
        "col_start": "A",            # 采集起始列（列字母）
        "col_end": "",               # 采集结束列，留空=到最后一个有数据的列
        "sheet_index": 1,            # 工作表序号（1 起）
        "header_keywords": "料号,物料,品名,规格,数量,交期,交货,订单,单价,金额",
        "column_map": "",            # 列名归一，每行「标准名 = 别名1, 别名2」
        "file_exts": ["xlsx", "xlsm", "xls"],
        "invoice_exts": ["pdf", "ofd", "jpg", "jpeg", "png"],  # 发票：只归档入清单，不做表格解析
        "skip_empty_rows": True,     # 跳过整行为空的行
        "ffill_header": True,        # 表头合并单元格向右填充
        "convert_serial_date": True, # 日期列的数字序列号转成日期文本
    },
    # ---------------- 目录 ----------------
    "paths": {
        "attach_dir": _p("attach"),     # 附件归档（按年/月两级）
        "out_dir": _p("out"),           # 汇总清单输出
        "log_dir": _p("logs"),          # 运行日志（按月滚动）
        "dead_dir": _p("dead"),         # 解析失败附件副本
        "ledger_path": str(LEDGER_FILE.as_posix()),
    },
    # ---------------- SQL Server（可选） ----------------
    "sqlserver": {
        "enabled": False,
        "driver": "ODBC Driver 17 for SQL Server",
        "server": "127.0.0.1",
        "port": 1433,
        "database": "",
        "auth": "sql",              # sql=账号密码；windows=Windows 身份验证
        "user": "",
        "password_enc": "",
        "table": "dbo.MailAttachDetail",
        "auto_create": True,        # 表不存在时自动建表
        "truncate_before": False,   # 导入前清空目标表
        "batch_size": 500,
    },
    # ---------------- 自动回复（可选） ----------------
    "autoreply": {
        "enabled": False,
        "use_mail_account": True,        # 复用收件账号与口令发信
        "smtp_host": "smtp.example.com",
        "smtp_port": 465,
        "smtp_ssl": True,               # 465 用 SSL；587 请关闭并改走 STARTTLS
        "smtp_user": "",
        "smtp_password_enc": "",
        "from_name": "采购部自动收件",
        "subject": "已自动收取：{主题}",
        "body": ("您好：\n\n"
                 "您发来的邮件《{主题}》及附件（共 {附件数} 个）已由系统自动收取并登记，无需重复发送。\n\n"
                 "本邮件由系统自动发出，请勿直接回复。如需确认，请联系采购部。\n"),
        "only_excel_success": True,      # 仅当附件确实收取成功才回复
        "max_per_run": 50,               # 单轮最多回复多少封，防意外群发
        "interval_seconds": 2,           # 每封之间停顿，别把发信服务器打急
        "skip_self": True,               # 不回复自己发给自己的邮件
        "skip_auto": True,               # 不回应自动回复、退信，避免循环
    },
    # ---------------- 定时执行 ----------------
    "schedule": {
        "enabled": False,            # 默认关闭，由用户在工作时间自行开启
        "interval_hours": 1,         # 每隔几小时跑一次
        "workday_only": True,        # 仅周一至周五
        "run_on_start": False,       # 程序启动后立即跑一次
        "quiet_hours_enabled": False,  # 限定运行时段（避免半夜自动跑）
        "quiet_start": "08:00",
        "quiet_end": "20:00",
    },
}


# ----------------------------------------------------------------------------
# 四、口令混淆（防肩窥，非强加密）
# ----------------------------------------------------------------------------
_SECRET_KEY = b"GSD-MAIL-COLLECTOR-2026-HTZP-0592"


def encrypt_secret(text: str) -> str:
    """把明文口令转成可存 JSON 的字符串。空值返回空串。"""
    if not text:
        return ""
    raw = text.encode("utf-8")
    mixed = bytes(b ^ _SECRET_KEY[i % len(_SECRET_KEY)] for i, b in enumerate(raw))
    return "ENC1:" + base64.urlsafe_b64encode(mixed).decode("ascii")


def decrypt_secret(token: str) -> str:
    """还原口令；兼容历史明文。解码失败返回空串，不让界面崩。"""
    if not token:
        return ""
    if not isinstance(token, str) or not token.startswith("ENC1:"):
        return token  # 兼容早期直接存的明文
    try:
        raw = base64.urlsafe_b64decode(token[5:].encode("ascii"))
        plain = bytes(b ^ _SECRET_KEY[i % len(_SECRET_KEY)] for i, b in enumerate(raw))
        return plain.decode("utf-8")
    except Exception:
        return ""


# ----------------------------------------------------------------------------
# 四、登录要素清洗（口令 / 账号 / 收件服务器地址）
#     实测踩过的坑：从网页、微信、记事本复制口令，结尾常多一个不可见的换行。
#     IMAP 的 LOGIN 是单行协议，换行会把命令截成两段，服务器只回一句
#     BAD [b'Missing "\'']，看着像口令错了，其实是被脏字符害的。
#     另一类坑：把「网页邮箱地址 https://mail.xx.com:55000」当成 IMAP 主机，
#     55000 是网页端口，IMAP 是 993，域名也不一样，解析必然失败。
# ----------------------------------------------------------------------------
_CTRL_CHARS = re.compile(r"[\x00-\x1f\x7f]")          # 换行、制表、回车等
_INVISIBLE = re.compile(r"[\u200b-\u200f\u2028\u2029\ufeff]")   # 零宽、行分隔、BOM
_FULLWIDTH = str.maketrans({"。": ".", "：": ":", "／": "/", "＠": "@", "　": " "})


def clean_text(value: Any) -> str:
    """清洗单行输入：去掉首尾空白、一切控制字符与不可见字符。

    口令内部允许有空格（少数邮箱真有），所以只清首尾、不清中间。
    """
    if value is None:
        return ""
    text = str(value).translate(_FULLWIDTH)
    text = _INVISIBLE.sub("", text)
    text = _CTRL_CHARS.sub("", text)
    return text.strip()


def normalize_host(raw: Any) -> tuple[str, int | None, str]:
    """把用户粘进来的各种写法还原成纯 IMAP 主机名。

    返回值：(主机名, 地址里解析到的端口 或 None, 给用户看的一句提示 或 空串)

    能认的写法：
        imap.example.com                 -> imap.example.com
        imap.example.com:993             -> imap.example.com  + 端口 993
        https://mail.example.com:55000   -> mail.example.com（丢弃网页端口）
        demo@example.com             -> example.com（误把邮箱当服务器时的保底）
    """
    text = clean_text(raw)
    if not text:
        return "", None, ""
    hints: list[str] = []

    had_scheme = "://" in text
    if had_scheme:
        text = text.split("://", 1)[1]
        hints.append("已去掉 https:// 之类的协议头")

    # 去掉路径、查询串、锚点
    for sep in ("/", "\\", "?", "#"):
        if sep in text:
            text = text.split(sep, 1)[0]
            hints.append("已去掉网址里的路径部分")
            break

    if "@" in text:
        text = text.rsplit("@", 1)[1]
        hints.append("地址里带 @，已只取 @ 后面的主机名")

    port: int | None = None
    if not text.startswith("[") and ":" in text:       # IPv6 字面量形如 [::1]，不拆端口
        host_part, port_part = text.rsplit(":", 1)
        port_part = port_part.strip()
        if port_part.isdigit() and 0 < int(port_part) < 65536:
            port = int(port_part)
            text = host_part
        else:
            text = host_part
            hints.append(f"「{port_part}」不是有效端口，已忽略")

    if had_scheme and port:
        hints.append(f"这是个网页地址，{port} 是网页端口、不是 IMAP 端口，请按服务商给的 IMAP 端口填写")
        port = None

    text = text.strip().strip(".")
    return text.lower(), port, "；".join(hints)


# ----------------------------------------------------------------------------
# 五、配置读写
# ----------------------------------------------------------------------------
def _deep_merge(base: dict, patch: dict) -> dict:
    """把 patch 合并进 base 的副本（嵌套字典逐层合并，列表整体替换）。"""
    out = copy.deepcopy(base)
    for key, value in (patch or {}).items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _deep_merge(out[key], value)
        else:
            out[key] = value
    return out


def load_config() -> dict[str, Any]:
    """读取配置；文件不存在或损坏时返回默认配置，不让程序起不来。"""
    DEFAULT_CONFIG["paths"]["ledger_path"] = LEDGER_FILE.as_posix()
    if not CONFIG_FILE.exists():
        cfg = copy.deepcopy(DEFAULT_CONFIG)
        save_config(cfg)
        return cfg
    try:
        raw = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        cfg = _deep_merge(DEFAULT_CONFIG, raw)
    except Exception:
        cfg = copy.deepcopy(DEFAULT_CONFIG)
    # 路径缺失时补默认值（用户可能手工删过某些键）
    for key, value in DEFAULT_CONFIG["paths"].items():
        if not cfg["paths"].get(key):
            cfg["paths"][key] = value
    return cfg


def save_config(cfg: dict[str, Any]) -> None:
    """保存配置，UTF-8 无 BOM、缩进 2 空格，方便人工查改。"""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    CONFIG_FILE.write_text(
        json.dumps(cfg, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def import_config_data(patch: dict[str, Any]) -> dict[str, Any]:
    """把外来配置（别人电脑上导出的备份）合并成可直接保存的完整配置。

    两条硬规矩：
    1. `paths` 段一律丢弃。备份里存的是导出的那台机器的绝对路径，
       换台电脑基本不存在，留着只会让程序把附件写到不存在的目录。
    2. 用默认配置做底再逐层合并，外来文件缺哪个键就补默认值，
       旧版本导出的文件拿到新版本程序里也不会缺项报错。
    """
    if not isinstance(patch, dict):
        raise ValueError("配置内容不是键值对结构")
    cleaned = {k: v for k, v in patch.items() if k != "paths"}
    return _deep_merge(DEFAULT_CONFIG, cleaned)


def ensure_dirs(cfg: dict[str, Any]) -> None:
    """确保所有工作目录存在。"""
    for key in ("attach_dir", "out_dir", "log_dir", "dead_dir"):
        Path(cfg["paths"][key]).mkdir(parents=True, exist_ok=True)
    Path(cfg["paths"]["log_dir"], "archive").mkdir(parents=True, exist_ok=True)
    Path(cfg["paths"]["ledger_path"]).parent.mkdir(parents=True, exist_ok=True)


def parse_list(text: str) -> list[str]:
    """把「逗号 / 顿号 / 分号 / 换行」分隔的配置项拆成列表。"""
    if not text:
        return []
    normalized = text.replace("，", ",").replace("、", ",").replace(";", ",").replace("\n", ",")
    return [x.strip() for x in normalized.split(",") if x.strip()]


def parse_int(value: Any, default: int, minimum: int | None = None, maximum: int | None = None) -> int:
    """安全取整数：界面输入了空值或乱字符也不炸，回落到默认值。"""
    try:
        num = int(str(value).strip())
    except Exception:
        num = default
    if minimum is not None and num < minimum:
        num = minimum
    if maximum is not None and num > maximum:
        num = maximum
    return num
