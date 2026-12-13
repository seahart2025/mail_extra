# -*- coding: utf-8 -*-
"""
gui.py —— 主界面

布局：
    顶部渐变标题条（工具名 / 版本）
    中部四个页签：邮箱配置 · 采集规则 · 输出与归档 · 运行监控
    底部固定页脚（开发单位 / 开发者 / 服务电话）

设计原则：
1. 所有耗时动作（测试连接、采集、入库）都在后台线程跑，界面不卡；
2. 配置改动通过「保存配置」或「开始采集」落盘，下次打开自动回填；
3. 日志区通过队列中转，跨线程安全，按级别着色。
"""
from __future__ import annotations

import copy
import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from config import (APP_BUILD, APP_NAME, APP_NAME_EN, APP_SUBTITLE, APP_VERSION,
                    DEVELOPER, SERVICE_TEL, TECH_WECHAT, UPDATE_URLS, VENDOR_NAME, WEBSITE,
                    WEBSITE_URL, clean_text, decrypt_secret, encrypt_secret,
                    import_config_data, load_config, normalize_host, parse_int, save_config,
                    site_url)
from collector_service import CollectorService
from excel_reader import index_to_col
from logger_setup import CollectorLogger
from mail_reply import AutoReplier, ReplyError
from scheduler import WorkdayScheduler
from sqlserver_sink import SqlServerSink, SqlSinkError, available_drivers, pyodbc_ready
from update_checker import check_for_update

# ---------------------------------------------------------------- 配色
# 字体按平台选：mac 没有微软雅黑，Linux 通常也没有，用错字体会整体退回默认字
if sys.platform == "darwin":
    FONT, MONO = "PingFang SC", "Menlo"
elif sys.platform.startswith("win"):
    FONT, MONO = "Microsoft YaHei UI", "Consolas"
else:
    FONT, MONO = "Noto Sans CJK SC", "DejaVu Sans Mono"
PRIMARY = "#1B4F8A"
PRIMARY_DARK = "#123A66"
PRIMARY_LIGHT = "#2E86DE"
BG = "#F4F7FB"
CARD = "#FFFFFF"
BORDER = "#DCE4EF"
TEXT = "#22303C"
MUTED = "#6B7C8F"
OK = "#1E7B45"
WARN = "#B26A00"
ERR = "#C0392B"

COL_LETTERS = [""] + [index_to_col(i) for i in range(1, 60)]


def open_folder(path: str) -> None:
    """在系统文件管理器里打开目录（Windows 资源管理器 / macOS 访达 / Linux）。"""
    target = Path(path)
    target.mkdir(parents=True, exist_ok=True)
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(target))          # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(target)])
        else:
            subprocess.Popen(["xdg-open", str(target)])
    except Exception:
        pass


class MainWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.cfg = load_config()
        self.logger = CollectorLogger(self.cfg["paths"]["log_dir"])
        self.worker: threading.Thread | None = None
        self.stop_event = threading.Event()
        self._ui_queue: queue.Queue = queue.Queue()
        self.vars: dict[str, tk.Variable] = {}
        self.stat_labels: dict[str, tk.Label] = {}

        self.title(f"{APP_NAME}  {APP_VERSION}")
        self.configure(bg=BG)

        # 按系统 DPI 缩放：150% 屏上界面与字体一起放大，而不是模糊或挤成一团
        self.scale = self._detect_scale()
        try:
            self.tk.call("tk", "scaling", 96 * self.scale / 72.0)
        except Exception:
            pass

        self.minsize(int(1020 * self.scale), int(700 * self.scale))
        self._center(int(1180 * self.scale), int(820 * self.scale))

        self._init_style()
        self._build_ui()
        self._load_config_to_ui()
        self._poll_log()

        # 定时器：始终起线程，配置里 enabled 决定要不要真跑，
        # 这样在界面上勾一下就能立刻生效，不用重启程序。
        self._silent_run = False
        self.scheduler = WorkdayScheduler(
            self.cfg.get("schedule") or {},
            on_due=self._scheduled_collect,
            logger=self.logger,
            can_run=self._can_run_now,
        )
        self.scheduler.start()
        self._tick_schedule_label()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

        self.logger.stage(f"{APP_NAME} 启动")
        self.logger.info(f"版本 {APP_VERSION}｜开发：{VENDOR_NAME} {DEVELOPER}｜服务电话 {SERVICE_TEL}")
        self.logger.info(f"配置文件：{Path('data/config.json').resolve()}")
        ok, desc = pyodbc_ready()
        self.logger.info(("SQL Server 组件状态：" + desc) if ok else ("SQL Server 组件未就绪：" + desc))

    # ================================================================ 基础
    @staticmethod
    def _detect_scale() -> float:
        """系统 DPI 相对 96 的倍数，非 Windows 环境返回 1.0。"""
        try:
            from ctypes import windll
            dpi = windll.user32.GetDpiForSystem()
            return max(1.0, min(3.0, dpi / 96.0))
        except Exception:
            return 1.0

    def _center(self, width: int, height: int) -> None:
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = max(0, (screen_w - width) // 2)
        y = max(0, (screen_h - height) // 2 - 20)
        self.geometry(f"{width}x{height}+{x}+{y}")

    def _init_style(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(".", font=(FONT, 11), background=BG, foreground=TEXT)
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD)
        style.configure("TLabel", background=BG, foreground=TEXT)
        style.configure("Card.TLabel", background=CARD, foreground=TEXT)
        style.configure("Muted.TLabel", background=CARD, foreground=MUTED, font=(FONT, 10))
        style.configure("CardTitle.TLabel", background=CARD, foreground=PRIMARY,
                        font=(FONT, 12, "bold"))
        style.configure("Hint.TLabel", background=CARD, foreground=MUTED, font=(FONT, 9))
        style.configure("TEntry", fieldbackground="white", padding=5,
                        bordercolor="#C7D2E0", lightcolor="#C7D2E0", darkcolor="#C7D2E0",
                        insertcolor=TEXT)
        style.configure("TSpinbox", fieldbackground="white", padding=5, arrowsize=13,
                        bordercolor="#C7D2E0", lightcolor="#C7D2E0", darkcolor="#C7D2E0")
        style.configure("TCombobox", fieldbackground="white", padding=4,
                        bordercolor="#C7D2E0", arrowcolor=PRIMARY)
        style.map("TCombobox", fieldbackground=[("readonly", "white")],
                  selectbackground=[("readonly", "white")],
                  selectforeground=[("readonly", TEXT)])
        style.configure("TButton", padding=(14, 7), font=(FONT, 11))
        style.configure("Primary.TButton", background=PRIMARY, foreground="white",
                        padding=(18, 9), font=(FONT, 11, "bold"), borderwidth=0)
        style.map("Primary.TButton",
                  background=[("active", PRIMARY_DARK), ("disabled", "#AFC0D4")],
                  foreground=[("disabled", "#F2F6FA")])
        style.configure("Danger.TButton", background="#D9534F", foreground="white",
                        padding=(14, 8), font=(FONT, 11, "bold"), borderwidth=0)
        style.map("Danger.TButton",
                  background=[("active", "#B93A36"), ("disabled", "#D5DCE6")],
                  foreground=[("disabled", "#94A3B4")])
        style.configure("Ghost.TButton", background=CARD, foreground=PRIMARY, padding=(13, 7))
        style.map("Ghost.TButton", background=[("active", "#E8F0FA"), ("disabled", "#F0F3F7")],
                  foreground=[("disabled", "#A9B4C2")])
        style.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(2, 8, 2, 0))
        style.configure("TNotebook.Tab", background="#E4EBF5", foreground="#44546A",
                        padding=(22, 10), font=(FONT, 11))
        style.map("TNotebook.Tab",
                  background=[("selected", CARD)],
                  foreground=[("selected", PRIMARY)],
                  font=[("selected", (FONT, 11, "bold"))])
        style.configure("TProgressbar", troughcolor="#DCE6F2", background=PRIMARY_LIGHT,
                        borderwidth=0, thickness=10)
        style.configure("Vertical.TScrollbar", background="#C7D2E0", troughcolor="#F2F6FA",
                        bordercolor="#F2F6FA", arrowcolor="#6B7C8F", arrowsize=12,
                        borderwidth=0, relief="flat")
        style.map("Vertical.TScrollbar", background=[("active", "#AFC0D4")])
        style.configure("TCheckbutton", background=CARD, foreground=TEXT, font=(FONT, 10))
        style.map("TCheckbutton", background=[("active", CARD)])
        style.configure("TRadiobutton", background=CARD, foreground=TEXT, font=(FONT, 10))
        style.map("TRadiobutton", background=[("active", CARD)])

    # ================================================================ 布局
    def _build_ui(self) -> None:
        self._build_header()
        # 页脚先 pack：否则会被 expand 的正文区吃光空间，底部什么都不显示
        self._build_footer()

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, padx=14, pady=(10, 6))
        self.notebook = ttk.Notebook(body)
        self.notebook.pack(fill="both", expand=True)

        self.page_mail = ttk.Frame(self.notebook)
        self.page_parse = ttk.Frame(self.notebook)
        self.page_reply = ttk.Frame(self.notebook)
        self.page_output = ttk.Frame(self.notebook)
        self.page_run = ttk.Frame(self.notebook)
        self.page_schedule = ttk.Frame(self.notebook)
        self.page_help = ttk.Frame(self.notebook)
        self.notebook.add(self.page_mail, text="  邮箱配置  ")
        self.notebook.add(self.page_parse, text="  采集规则  ")
        self.notebook.add(self.page_reply, text="  自动回复  ")
        self.notebook.add(self.page_output, text="  输出与归档  ")
        self.notebook.add(self.page_run, text="  运行监控  ")
        self.notebook.add(self.page_schedule, text="  定时执行  ")
        self.notebook.add(self.page_help, text="  使用说明  ")

        self._build_page_mail()
        self._build_page_parse()
        self._build_page_reply()
        self._build_page_output()
        self._build_page_run()
        self._build_page_schedule()
        self._build_page_help()

    # ---------------------------------------------------------------- 页头
    def _build_header(self) -> None:
        self.header = tk.Canvas(self, height=96, highlightthickness=0, bg=PRIMARY)
        self.header.pack(fill="x", side="top")
        self.header.bind("<Configure>", lambda e: self._draw_header(e.width))

    def _draw_header(self, width: int) -> None:
        canvas = self.header
        canvas.delete("all")
        height = 96
        steps = 96
        for i in range(steps):
            t = i / steps
            r = int(0x12 + (0x2E - 0x12) * t)
            g = int(0x3A + (0x86 - 0x3A) * t)
            b = int(0x66 + (0xDE - 0x66) * t)
            canvas.create_line(0, i * height / steps, width, i * height / steps,
                               fill=f"#{r:02x}{g:02x}{b:02x}")
        canvas.create_text(28, 34, text=APP_NAME, anchor="w", fill="#FFFFFF",
                           font=(FONT, 21, "bold"))
        canvas.create_text(30, 70, text=f"{APP_SUBTITLE}　·　{APP_NAME_EN}", anchor="w",
                           fill="#C9DCF5", font=(FONT, 10))
        canvas.create_text(width - 24, 32, text=APP_VERSION, anchor="e", fill="#DCEAFB",
                           font=(FONT, 10, "bold"))
        canvas.create_text(width - 24, 62, text=f"开发：{VENDOR_NAME}  {DEVELOPER}",
                           anchor="e", fill="#C9DCF5", font=(FONT, 9))

    # ---------------------------------------------------------------- 页脚
    def _build_footer(self) -> None:
        footer = tk.Frame(self, bg="#0F2B4D", height=42)
        footer.pack(fill="x", side="bottom")
        footer.pack_propagate(False)
        tk.Label(footer, text=f"开发单位：{VENDOR_NAME}　　开发者：{DEVELOPER}",
                 bg="#0F2B4D", fg="#C9DCF5", font=(FONT, 9)).pack(side="left", padx=18)
        tk.Label(footer, text=f"服务电话 {SERVICE_TEL}", bg="#0F2B4D", fg="#FFFFFF",
                 font=(FONT, 10, "bold")).pack(side="right", padx=(0, 18))
        link = tk.Label(footer, text=f"官网 {WEBSITE}", bg="#0F2B4D", fg="#7FD1FF",
                        font=(FONT, 9, "underline"), cursor="hand2")
        link.pack(side="right", padx=(0, 10))
        link.bind("<Button-1>", lambda _event: self._open_website())
        tk.Label(footer, text=f"技术支持微信 {TECH_WECHAT}　|", bg="#0F2B4D", fg="#9FBBD8",
                 font=(FONT, 9)).pack(side="right", padx=(0, 10))

    # ---------------------------------------------------------------- 卡片/控件
    def _card(self, parent, title: str, hint: str = "") -> ttk.Frame:
        outer = tk.Frame(parent, bg=CARD, highlightthickness=1, highlightbackground=BORDER,
                         bd=0)
        inner = ttk.Frame(outer, style="Card.TFrame")
        inner.pack(fill="both", expand=True, padx=16, pady=14)
        ttk.Label(inner, text=title, style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=8, sticky="w", pady=(0, 2))
        if hint:
            ttk.Label(inner, text=hint, style="Hint.TLabel").grid(
                row=1, column=0, columnspan=8, sticky="w", pady=(0, 10))
        else:
            ttk.Frame(inner, style="Card.TFrame", height=8).grid(row=1, column=0)
        inner.body_row = 2  # type: ignore[attr-defined]
        return inner

    def _field(self, parent, row: int, col: int, label: str, var: tk.Variable,
               kind: str = "entry", values: list | None = None, width: int = 22,
               show: str | None = None) -> tk.Widget:
        ttk.Label(parent, text=label, style="Card.TLabel").grid(
            row=row, column=col * 2, sticky="e", padx=(4, 8), pady=5)
        if kind == "combo":
            widget = ttk.Combobox(parent, textvariable=var, values=values or [],
                                  width=width - 2, state="readonly")
        elif kind == "spin":
            widget = ttk.Spinbox(parent, textvariable=var, from_=1, to=9999,
                                 width=width - 4, increment=1)
        else:
            widget = ttk.Entry(parent, textvariable=var, width=width)
            if show:
                widget.configure(show=show)
        widget.grid(row=row, column=col * 2 + 1, sticky="we", padx=(0, 12), pady=5)
        parent.columnconfigure(col * 2 + 1, weight=1)
        return widget

    def _checkbox(self, parent, row: int, col: int, text: str, var: tk.Variable,
                  columnspan: int = 2) -> None:
        ttk.Checkbutton(parent, text=text, variable=var).grid(
            row=row, column=col * 2, columnspan=columnspan * 2, sticky="w", padx=(4, 8), pady=4)

    # ---- 勾选控件用 tk 原生样式（系统「√」），clam 主题的「×」容易被误读成取消 ----
    def _check(self, parent, text: str, var: tk.Variable, *, row: int | None = None,
               col: int = 0, columnspan: int = 4, pady: int = 4, padx: tuple = (4, 10),
               side: str | None = None, command=None) -> tk.Checkbutton:
        widget = tk.Checkbutton(
            parent, text=text, variable=var, command=command,
            bg=CARD, fg=TEXT, activebackground=CARD, activeforeground=TEXT,
            font=(FONT, 10), anchor="w", bd=0, highlightthickness=0,
            selectcolor="white", cursor="hand2", padx=2,
        )
        if side:
            widget.pack(side=side, padx=padx)
        else:
            widget.grid(row=row, column=col, columnspan=columnspan, sticky="w",
                        padx=padx, pady=pady)
        return widget

    def _radio(self, parent, text: str, value: str, var: tk.Variable,
               side: str = "left", padx: tuple = (4, 18)) -> tk.Radiobutton:
        widget = tk.Radiobutton(
            parent, text=text, value=value, variable=var,
            bg=CARD, fg=TEXT, activebackground=CARD, activeforeground=TEXT,
            font=(FONT, 10), anchor="w", bd=0, highlightthickness=0,
            selectcolor="white", cursor="hand2", padx=2,
        )
        widget.pack(side=side, padx=padx)
        return widget

    # ================================================================ 页 1 邮箱
    def _build_page_mail(self) -> None:
        page = self.page_mail
        page.columnconfigure(0, weight=3)
        page.columnconfigure(1, weight=2)
        page.rowconfigure(0, weight=1)

        left = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=8)
        box = ttk.Frame(left, style="Card.TFrame")
        box.pack(fill="both", expand=True, padx=18, pady=16)
        ttk.Label(box, text="邮箱连接参数", style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w")
        ttk.Label(box, text="IMAP 只读采集，不会改变邮件的已读状态", style="Hint.TLabel").grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(2, 12))

        v = self.vars
        v["host"] = tk.StringVar()
        v["port"] = tk.StringVar(value="993")
        v["ssl"] = tk.BooleanVar(value=True)
        v["verify_cert"] = tk.BooleanVar(value=False)
        v["user"] = tk.StringVar()
        v["password"] = tk.StringVar()
        v["folder"] = tk.StringVar(value="INBOX")
        v["lookback_days"] = tk.StringVar(value="3")
        v["max_mails"] = tk.StringVar(value="300")
        v["max_attach_mb"] = tk.StringVar(value="50")

        self._field(box, 2, 0, "收件服务器", v["host"], width=22)
        self._field(box, 2, 1, "端口", v["port"], width=8)
        self._field(box, 3, 0, "邮箱账号", v["user"], width=22)
        pwd_entry = self._field(box, 3, 1, "邮箱口令", v["password"], width=18, show="*")
        self._field(box, 4, 0, "采集文件夹", v["folder"], width=22)
        self._field(box, 4, 1, "回看天数", v["lookback_days"], kind="spin", width=8)
        self._field(box, 5, 0, "单轮上限（封）", v["max_mails"], kind="spin", width=10)
        self._field(box, 5, 1, "附件上限（MB）", v["max_attach_mb"], width=8)

        self._check(box, "使用 SSL/TLS 加密端口", v["ssl"], row=6, col=0, columnspan=2,
                    pady=(10, 2))
        self._check(box, "校验服务器证书（内网自签证书请勿勾选）", v["verify_cert"],
                    row=6, col=2, columnspan=2, pady=(10, 2))

        show_pwd = tk.BooleanVar(value=False)
        self._check(box, "显示口令", show_pwd, row=7, col=0, columnspan=2, pady=(2, 8),
                    command=lambda: pwd_entry.configure(show="" if show_pwd.get() else "*"))
        buttons = ttk.Frame(box, style="Card.TFrame")
        buttons.grid(row=8, column=0, columnspan=4, sticky="w", pady=(14, 0))
        self.test_mail_btn = ttk.Button(buttons, text="测试连接", style="Ghost.TButton",
                                        command=self._test_mail)
        self.test_mail_btn.pack(side="left")
        ttk.Button(buttons, text="保存配置", style="Primary.TButton",
                   command=lambda: self._save_config_from_ui(notify=True)).pack(side="left", padx=8)

        # 采集流程说明：既填补版面，也让人一眼看懂程序干了什么
        ttk.Separator(box, orient="horizontal").grid(row=9, column=0, columnspan=4,
                                                    sticky="we", pady=(18, 12))
        ttk.Label(box, text="一次采集会依次做这些事", style="Card.TLabel",
                  font=(FONT, 10, "bold")).grid(row=10, column=0, columnspan=4,
                                                sticky="w", padx=4)
        flow = (
            "① 只读连接邮箱 → ② 按发件域名、主题关键词过滤\n"
            "③ 附件按「年 / 月」归档（文件名带哈希）→ ④ 按表头行号、数据行号、起始列与结束列解析\n"
            "⑤ 台账按 Message-ID 与附件哈希去重 → ⑥ 合并成大清单（可选写入 SQL Server）\n"
            "配置保存在 data/config.json，整个程序目录拷到别的机器即可直接运行。"
        )
        ttk.Label(box, text=flow, style="Hint.TLabel", justify="left").grid(
            row=11, column=0, columnspan=4, sticky="w", padx=4, pady=(6, 0))

        tip = tk.Frame(box, bg="#EEF4FB", highlightthickness=1, highlightbackground="#DCE7F5")
        tip.grid(row=12, column=0, columnspan=4, sticky="we", pady=(16, 0))
        tk.Label(tip, text="收件服务器只填主机名（如 imap.example.com），粘成 https:// 网页地址会自动纠正；\n采集全程只读，不会改动邮箱里的任何邮件状态。",
                 bg="#EEF4FB", fg="#4A6584", font=(FONT, 9), anchor="w",
                 justify="left").pack(fill="x", padx=10, pady=8)

        # 右侧：过滤条件
        right = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        right.grid(row=0, column=1, sticky="nsew", pady=8)
        box2 = ttk.Frame(right, style="Card.TFrame")
        box2.pack(fill="both", expand=True, padx=18, pady=16)
        ttk.Label(box2, text="采集过滤条件", style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(box2, text="三条条件同时满足才会采集：域名、主题、附件（Excel 或发票）",
                  style="Hint.TLabel").grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 12))

        v["use_domain_filter"] = tk.BooleanVar(value=False)
        v["supplier_domains"] = tk.StringVar()
        v["use_subject_filter"] = tk.BooleanVar(value=False)
        v["subject_keywords"] = tk.StringVar()

        self._check(box2, "启用发件域名白名单", v["use_domain_filter"],
                    row=2, col=0, columnspan=2, pady=0)
        ttk.Label(box2, text="供应商域名（逗号分隔）", style="Card.TLabel").grid(
            row=3, column=0, sticky="w", padx=4, pady=(6, 2))
        ttk.Entry(box2, textvariable=v["supplier_domains"]).grid(
            row=4, column=0, columnspan=2, sticky="we", padx=4, pady=(0, 10))
        ttk.Label(box2, text="例：adhr.com.cn, abc.com（留空表示不限）", style="Hint.TLabel").grid(
            row=5, column=0, columnspan=2, sticky="w", padx=4)

        self._check(box2, "启用主题关键词过滤", v["use_subject_filter"],
                    row=6, col=0, columnspan=2, pady=(14, 0))
        ttk.Label(box2, text="主题关键词（逗号分隔）", style="Card.TLabel").grid(
            row=7, column=0, sticky="w", padx=4, pady=(6, 2))
        ttk.Entry(box2, textvariable=v["subject_keywords"]).grid(
            row=8, column=0, columnspan=2, sticky="we", padx=4, pady=(0, 10))
        ttk.Label(box2, text="例：回复, 交期, 提货通知（留空表示不限）", style="Hint.TLabel").grid(
            row=9, column=0, columnspan=2, sticky="w", padx=4)

        box2.columnconfigure(0, weight=1)
        ttk.Label(box2, text="提示：采集账号建议由 IT 单独开设只读账号，\n"
                             "避免使用个人邮箱，口令轮换时只改本页一处。",
                  style="Hint.TLabel", justify="left").grid(
            row=11, column=0, columnspan=2, sticky="w", padx=4, pady=(18, 0))

        imap_tip = tk.Frame(box2, bg="#EEF4FB", highlightthickness=1, highlightbackground="#DCE7F5")
        imap_tip.grid(row=12, column=0, columnspan=2, sticky="we", pady=(18, 0))
        tk.Label(imap_tip,
                 text="常见 IMAP 服务器地址\n"
                      "企业自建：向 IT 索取，一般 mail.公司域名\n"
                      "腾讯企业邮：imap.exmail.qq.com\n"
                      "网易企业邮：imap.qiye.163.com\n"
                      "阿里企业邮：imap.mxhichina.com\n"
                      "Office 365：outlook.office365.com",
                 bg="#EEF4FB", fg="#4A6584", font=(FONT, 9),
                 anchor="w", justify="left").pack(fill="x", padx=10, pady=8)

    # ================================================================ 页 2 采集规则
    def _build_page_parse(self) -> None:
        page = self.page_parse
        page.columnconfigure(0, weight=3)
        page.columnconfigure(1, weight=2)
        page.rowconfigure(0, weight=1)

        left = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=8)
        box = ttk.Frame(left, style="Card.TFrame")
        box.pack(fill="both", expand=True, padx=18, pady=16)
        ttk.Label(box, text="附件采集规则（Excel 与发票）", style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w")
        ttk.Label(box, text="行号、列号均从 1 开始计数，与 Excel 左侧行号、顶部列标一一对应",
                  style="Hint.TLabel").grid(row=1, column=0, columnspan=4, sticky="w", pady=(2, 12))

        v = self.vars
        v["mode"] = tk.StringVar(value="auto")
        v["header_row"] = tk.StringVar(value="1")
        v["data_start_row"] = tk.StringVar(value="2")
        v["col_start"] = tk.StringVar(value="A")
        v["col_end"] = tk.StringVar(value="")
        v["sheet_index"] = tk.StringVar(value="1")
        v["header_keywords"] = tk.StringVar()
        v["ext_xlsx"] = tk.BooleanVar(value=True)
        v["ext_xlsm"] = tk.BooleanVar(value=True)
        v["ext_xls"] = tk.BooleanVar(value=True)
        v["inv_pdf"] = tk.BooleanVar(value=True)
        v["inv_ofd"] = tk.BooleanVar(value=True)
        v["inv_img"] = tk.BooleanVar(value=True)
        v["skip_empty_rows"] = tk.BooleanVar(value=True)
        v["ffill_header"] = tk.BooleanVar(value=True)
        v["convert_serial_date"] = tk.BooleanVar(value=True)

        mode_box = ttk.Frame(box, style="Card.TFrame")
        mode_box.grid(row=2, column=0, columnspan=4, sticky="w", pady=(0, 6))
        self._radio(mode_box, "自动探测表头行（推荐）", "auto", v["mode"], padx=(4, 18))
        self._radio(mode_box, "按固定行号采集", "manual", v["mode"])

        self._field(box, 3, 0, "表头所在行号", v["header_row"], kind="spin", width=12)
        self._field(box, 3, 1, "数据起始行号", v["data_start_row"], kind="spin", width=12)
        self._field(box, 4, 0, "起始列", v["col_start"], kind="combo", values=COL_LETTERS, width=10)
        self._field(box, 4, 1, "结束列（留空到最后）", v["col_end"], kind="combo", values=COL_LETTERS, width=10)
        self._field(box, 5, 0, "工作表序号", v["sheet_index"], kind="spin", width=12)
        ttk.Label(box, text="表头关键词（自动探测用，逗号分隔）", style="Card.TLabel").grid(
            row=6, column=0, sticky="w", padx=4, pady=(10, 2))
        ttk.Entry(box, textvariable=v["header_keywords"]).grid(
            row=7, column=0, columnspan=4, sticky="we", padx=4)

        ttk.Label(box, text="采集文件类型", style="Card.TLabel").grid(
            row=8, column=0, sticky="w", padx=4, pady=(14, 2))
        ext_box = ttk.Frame(box, style="Card.TFrame")
        ext_box.grid(row=9, column=0, columnspan=4, sticky="w")
        self._check(ext_box, ".xlsx", v["ext_xlsx"], side="left", padx=(4, 14))
        self._check(ext_box, ".xlsm", v["ext_xlsm"], side="left", padx=(0, 14))
        self._check(ext_box, ".xls（需 xlrd）", v["ext_xls"], side="left", padx=(0, 4))

        inv_box = ttk.Frame(box, style="Card.TFrame")
        inv_box.grid(row=9, column=1, columnspan=3, sticky="w", padx=(18, 0))
        ttk.Label(inv_box, text="发票类：", style="Card.TLabel").pack(side="left")
        self._check(inv_box, "PDF", v["inv_pdf"], side="left", padx=(4, 10))
        self._check(inv_box, "OFD", v["inv_ofd"], side="left", padx=(0, 10))
        self._check(inv_box, "图片(JPG/PNG)", v["inv_img"], side="left", padx=(0, 4))
        ttk.Label(box, text="发票只归档并进清单，不做表格解析；需要识别发票号码、金额可另做定制",
                  style="Hint.TLabel").grid(row=10, column=0, columnspan=4, sticky="w",
                                            padx=4, pady=(2, 0))

        ttk.Label(box, text="解析选项", style="Card.TLabel").grid(
            row=11, column=0, sticky="w", padx=4, pady=(14, 2))
        opt_box = ttk.Frame(box, style="Card.TFrame")
        opt_box.grid(row=12, column=0, columnspan=4, sticky="w")
        self._check(opt_box, "跳过空行", v["skip_empty_rows"], side="left", padx=(4, 14))
        self._check(opt_box, "表头合并单元格向右填充", v["ffill_header"], side="left", padx=(0, 14))
        self._check(opt_box, "日期序列号转日期", v["convert_serial_date"], side="left", padx=(0, 4))

        ttk.Label(box, text="列名归一（可选，每行：标准列名 = 别名1, 别名2）",
                  style="Card.TLabel").grid(row=13, column=0, columnspan=4, sticky="w",
                                            padx=4, pady=(14, 2))
        self.column_map_text = tk.Text(box, height=2, font=(FONT, 9), relief="solid", bd=1,
                                       bg="white", fg=TEXT, padx=6, pady=4, wrap="none")
        self.column_map_text.grid(row=14, column=0, columnspan=4, sticky="we", padx=4)

        btn = ttk.Frame(box, style="Card.TFrame")
        btn.grid(row=15, column=0, columnspan=4, sticky="w", pady=(14, 0))
        ttk.Button(btn, text="保存配置", style="Primary.TButton",
                   command=lambda: self._save_config_from_ui(notify=True)).pack(side="left", padx=4)

        # 右侧说明
        right = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        right.grid(row=0, column=1, sticky="nsew", pady=8)
        box2 = ttk.Frame(right, style="Card.TFrame")
        box2.pack(fill="both", expand=True, padx=18, pady=16)
        ttk.Label(box2, text="规则怎么填", style="CardTitle.TLabel").pack(anchor="w")
        tips = (
            "【示例】供应商回函：\n"
            "　第 1 行：提货通知单（大标题）\n"
            "　第 2 行：供应商：某某公司\n"
            "　第 3 行：料号 | 品名 | 数量 | 交期\n"
            "　第 4 行起：数据\n\n"
            "对应配置：\n"
            "　表头所在行号 = 3\n"
            "　数据起始行号 = 4\n"
            "　起始列 A，结束列 D\n\n"
            "【自动模式】拿关键词在前 12 行里找\n"
            "命中最多的一行当表头，适合标题压了\n"
            "好几行的模板。\n\n"
            "【手动模式】完全按填写的行号列号\n"
            "取值，不做猜测，适合格式固定的模板。\n\n"
            "【列名归一】各家叫法不同时对齐：\n"
            "　料号 = 物料编码, 物料号\n"
            "　交期 = 交货日期, 到货日期\n"
            "明细表里就只会有一列「料号」。\n\n"
            "解析失败的文件进「异常待核」表，\n"
            "不会中断整批采集。"
        )
        ttk.Label(box2, text=tips, style="Card.TLabel", justify="left",
                  wraplength=330).pack(anchor="w", pady=(10, 0))

    # ================================================================ 页 3 输出与归档
    def _build_page_output(self) -> None:
        page = self.page_output
        page.columnconfigure(0, weight=1)
        # 两张卡片按内容高度排布，多出来的空间留给底部空白，避免内容被裁切
        page.rowconfigure(0, weight=0)
        page.rowconfigure(1, weight=0)
        page.rowconfigure(2, weight=1)

        # 目录
        top = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        top.grid(row=0, column=0, columnspan=2, sticky="nsew", pady=(8, 6))
        box = ttk.Frame(top, style="Card.TFrame")
        box.pack(fill="both", expand=True, padx=18, pady=14)

        head = ttk.Frame(box, style="Card.TFrame")
        head.grid(row=0, column=0, columnspan=4, sticky="we")
        ttk.Label(head, text="目录设置", style="CardTitle.TLabel").pack(side="left")
        ttk.Button(head, text="保存配置", style="Ghost.TButton",
                   command=lambda: self._save_config_from_ui(notify=True)).pack(side="right")
        ttk.Label(box, text="附件按「年 / 月」两级归档，发票另放「发票 / 年 / 月」；清单文件名带时间戳，覆盖不了历史",
                  style="Hint.TLabel").grid(row=1, column=0, columnspan=4, sticky="w", pady=(2, 8))

        v = self.vars
        for key in ("attach_dir", "out_dir", "log_dir", "dead_dir"):
            v[key] = tk.StringVar()
        rows = [("附件归档目录", "attach_dir"), ("汇总输出目录", "out_dir"),
                ("运行日志目录", "log_dir"), ("异常附件目录", "dead_dir")]
        for idx, (label, key) in enumerate(rows):
            ttk.Label(box, text=label, style="Card.TLabel").grid(
                row=2 + idx, column=0, sticky="e", padx=(4, 8), pady=4)
            ttk.Entry(box, textvariable=v[key]).grid(
                row=2 + idx, column=1, columnspan=2, sticky="we", padx=(0, 8), pady=4)
            ttk.Button(box, text="浏览…", style="Ghost.TButton",
                       command=lambda k=key: self._browse_dir(k)).grid(
                row=2 + idx, column=3, sticky="e", padx=(0, 4))
        box.columnconfigure(1, weight=1)

        # SQL Server
        bottom = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        bottom.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=(0, 8))
        box2 = ttk.Frame(bottom, style="Card.TFrame")
        box2.pack(fill="both", expand=True, padx=18, pady=14)

        head2 = ttk.Frame(box2, style="Card.TFrame")
        head2.grid(row=0, column=0, columnspan=6, sticky="we")
        ttk.Label(head2, text="SQL Server 入库（可选）", style="CardTitle.TLabel").pack(side="left")
        ttk.Button(head2, text="保存配置", style="Ghost.TButton",
                   command=lambda: self._save_config_from_ui(notify=True)).pack(side="right")
        self.test_sql_btn = ttk.Button(head2, text="测试 SQL 连接", style="Ghost.TButton",
                                       command=self._test_sql)
        self.test_sql_btn.pack(side="right", padx=(0, 8))
        ttk.Label(box2, text="不勾选也照常生成 Excel 清单；勾选后每轮采集结果会写入指定表",
                  style="Hint.TLabel").grid(row=1, column=0, columnspan=6, sticky="w", pady=(2, 8))

        v["sql_enabled"] = tk.BooleanVar(value=False)
        v["sql_driver"] = tk.StringVar()
        v["sql_server"] = tk.StringVar()
        v["sql_port"] = tk.StringVar(value="1433")
        v["sql_database"] = tk.StringVar()
        v["sql_auth"] = tk.StringVar(value="sql")
        v["sql_user"] = tk.StringVar()
        v["sql_password"] = tk.StringVar()
        v["sql_table"] = tk.StringVar(value="dbo.MailAttachDetail")
        v["sql_auto_create"] = tk.BooleanVar(value=True)
        v["sql_truncate"] = tk.BooleanVar(value=False)

        self._check(box2, "启用 SQL Server 入库", v["sql_enabled"],
                    row=2, col=0, columnspan=2, pady=(0, 4))

        drivers = available_drivers() or ["ODBC Driver 17 for SQL Server",
                                          "ODBC Driver 18 for SQL Server",
                                          "SQL Server Native Client 11.0"]
        self._field(box2, 3, 0, "ODBC 驱动", v["sql_driver"], kind="combo", values=drivers, width=30)
        self._field(box2, 3, 1, "服务器", v["sql_server"], width=22)
        self._field(box2, 4, 0, "端口", v["sql_port"], width=10)
        self._field(box2, 4, 1, "数据库", v["sql_database"], width=22)
        self._field(box2, 5, 0, "认证方式", v["sql_auth"], kind="combo",
                    values=["sql", "windows"], width=14)
        self._field(box2, 5, 1, "用户名", v["sql_user"], width=22)
        self._field(box2, 6, 0, "口令", v["sql_password"], width=22, show="*")
        self._field(box2, 6, 1, "目标表", v["sql_table"], width=22)

        opt = ttk.Frame(box2, style="Card.TFrame")
        opt.grid(row=7, column=0, columnspan=6, sticky="w", pady=(6, 0))
        self._check(opt, "表不存在时自动建表", v["sql_auto_create"], side="left", padx=(4, 18))
        self._check(opt, "导入前清空目标表（TRUNCATE）", v["sql_truncate"], side="left", padx=(0, 4))

        self.sql_hint = ttk.Label(box2, text="", style="Hint.TLabel")
        self.sql_hint.grid(row=8, column=0, columnspan=6, sticky="w", padx=4, pady=(6, 0))

    # ================================================================ 页 4 运行
    def _build_page_run(self) -> None:
        page = self.page_run
        page.columnconfigure(0, weight=1)
        page.rowconfigure(4, weight=1)

        # 工具栏
        bar = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        bar.grid(row=0, column=0, sticky="we", pady=(8, 6))
        inner = ttk.Frame(bar, style="Card.TFrame")
        inner.pack(fill="x", padx=14, pady=12)

        self.btn_start = ttk.Button(inner, text="▶  开始采集", style="Primary.TButton",
                                    command=self._start_collect)
        self.btn_start.pack(side="left")
        self.btn_stop = ttk.Button(inner, text="■  停止", style="Danger.TButton",
                                   command=self._stop_collect, state="disabled")
        self.btn_stop.pack(side="left", padx=8)
        self.btn_rebuild = ttk.Button(inner, text="从归档目录重建清单", style="Ghost.TButton",
                                      command=self._rebuild)
        self.btn_rebuild.pack(side="left", padx=(16, 8))
        ttk.Button(inner, text="清空台账", style="Ghost.TButton",
                   command=self._clear_ledger).pack(side="left")
        ttk.Button(inner, text="归档日志", style="Ghost.TButton",
                   command=self._archive_logs).pack(side="right", padx=(4, 0))

        # 四个目录收进一个下拉，避免工具栏挤成一排
        dir_btn = ttk.Menubutton(inner, text="打开目录 ▾", style="Ghost.TButton")
        dir_menu = tk.Menu(dir_btn, tearoff=0, font=(FONT, 10))
        dir_menu.add_command(label="附件归档目录",
                             command=lambda: open_folder(self.cfg["paths"]["attach_dir"]))
        dir_menu.add_command(label="汇总输出目录",
                             command=lambda: open_folder(self.cfg["paths"]["out_dir"]))
        dir_menu.add_command(label="运行日志目录",
                             command=lambda: open_folder(self.cfg["paths"]["log_dir"]))
        dir_menu.add_command(label="异常附件目录",
                             command=lambda: open_folder(self.cfg["paths"]["dead_dir"]))
        dir_btn.configure(menu=dir_menu)
        dir_btn.pack(side="right", padx=4)

        # 统计卡片
        stat_bar = ttk.Frame(page)
        stat_bar.grid(row=1, column=0, sticky="we", pady=(0, 6))
        stats = [("扫描邮件", "mail", "封"), ("新增附件", "attach", "个"),
                 ("发票", "invoice", "个"), ("合并行数", "row", "行"),
                 ("异常文件", "bad", "个")]
        for idx, (label, key, unit) in enumerate(stats):
            card = tk.Frame(stat_bar, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
            card.grid(row=0, column=idx, sticky="nsew", padx=(0 if idx == 0 else 8, 0))
            stat_bar.columnconfigure(idx, weight=1)
            value = tk.Label(card, text="0", bg=CARD, fg=PRIMARY,
                             font=(FONT, 26, "bold"))
            value.pack(anchor="w", padx=18, pady=(10, 0))
            tk.Label(card, text=f"{label}（{unit}）", bg=CARD, fg=MUTED,
                     font=(FONT, 9)).pack(anchor="w", padx=18, pady=(0, 10))
            self.stat_labels[key] = value

        # 进度与状态
        prog = ttk.Frame(page)
        prog.grid(row=2, column=0, sticky="we", pady=(4, 6))
        self.progress = ttk.Progressbar(prog, mode="indeterminate", maximum=100, value=0)
        self.progress.pack(fill="x")
        self.status_var = tk.StringVar(value="就绪。填写邮箱配置后点「开始采集」。")
        ttk.Label(prog, textvariable=self.status_var, background=BG, foreground=MUTED,
                  font=(FONT, 10)).pack(anchor="w", pady=(6, 0))

        # 日志
        log_frame = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        log_frame.grid(row=4, column=0, sticky="nsew", pady=(0, 8))
        head = ttk.Frame(log_frame, style="Card.TFrame")
        head.pack(fill="x", padx=12, pady=(8, 0))
        ttk.Label(head, text="运行日志", style="CardTitle.TLabel").pack(side="left")
        ttk.Label(head, text="每行都同时写入 logs 目录，可一键归档", style="Hint.TLabel").pack(
            side="left", padx=10)

        text_wrap = tk.Frame(log_frame, bg=CARD)
        text_wrap.pack(fill="both", expand=True, padx=12, pady=(6, 12))
        self.log_text = tk.Text(text_wrap, height=14, bg="#FBFCFE", fg=TEXT, relief="flat",
                                font=(MONO, 10), wrap="word", padx=10, pady=8,
                                insertbackground=TEXT)
        scroll = ttk.Scrollbar(text_wrap, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.log_text.tag_configure("INFO", foreground="#44546A")
        self.log_text.tag_configure("OK", foreground=OK)
        self.log_text.tag_configure("WARN", foreground=WARN)
        self.log_text.tag_configure("ERROR", foreground=ERR)
        self.log_text.tag_configure("TIME", foreground="#8A94A6")
        self.log_text.configure(state="disabled")

    # ================================================================ 配置读写
    def _load_config_to_ui(self) -> None:
        cfg, v = self.cfg, self.vars
        mail = cfg.get("mail", {})
        v["host"].set(mail.get("host", ""))
        v["port"].set(str(mail.get("port", 993)))
        v["ssl"].set(bool(mail.get("ssl", True)))
        v["verify_cert"].set(bool(mail.get("verify_cert", False)))
        v["user"].set(mail.get("user", ""))
        v["password"].set(decrypt_secret(mail.get("password_enc", "")))
        v["folder"].set(mail.get("folder", "INBOX"))
        v["lookback_days"].set(str(mail.get("lookback_days", 3)))
        v["max_mails"].set(str(mail.get("max_mails", 300)))
        v["max_attach_mb"].set(str(mail.get("max_attach_mb", 50)))
        v["use_domain_filter"].set(bool(mail.get("use_domain_filter", False)))
        v["supplier_domains"].set(mail.get("supplier_domains", ""))
        v["use_subject_filter"].set(bool(mail.get("use_subject_filter", False)))
        v["subject_keywords"].set(mail.get("subject_keywords", ""))

        parse = cfg.get("parse", {})
        v["mode"].set(parse.get("mode", "auto"))
        v["header_row"].set(str(parse.get("header_row", 1)))
        v["data_start_row"].set(str(parse.get("data_start_row", 2)))
        v["col_start"].set(parse.get("col_start", "A"))
        v["col_end"].set(parse.get("col_end", ""))
        v["sheet_index"].set(str(parse.get("sheet_index", 1)))
        v["header_keywords"].set(parse.get("header_keywords", ""))
        exts = [str(x).lower().lstrip(".") for x in (parse.get("file_exts") or [])]
        v["ext_xlsx"].set("xlsx" in exts)
        v["ext_xlsm"].set("xlsm" in exts)
        v["ext_xls"].set("xls" in exts)
        inv = [str(x).lower().lstrip(".") for x in (parse.get("invoice_exts") or [])]
        v["inv_pdf"].set("pdf" in inv)
        v["inv_ofd"].set("ofd" in inv)
        v["inv_img"].set(any(x in inv for x in ("jpg", "jpeg", "png")))
        v["skip_empty_rows"].set(bool(parse.get("skip_empty_rows", True)))
        v["ffill_header"].set(bool(parse.get("ffill_header", True)))
        v["convert_serial_date"].set(bool(parse.get("convert_serial_date", True)))
        self.column_map_text.delete("1.0", "end")
        self.column_map_text.insert("1.0", parse.get("column_map", ""))

        paths = cfg.get("paths", {})
        for key in ("attach_dir", "out_dir", "log_dir", "dead_dir"):
            v[key].set(paths.get(key, ""))

        sql = cfg.get("sqlserver", {})
        v["sql_enabled"].set(bool(sql.get("enabled", False)))
        drivers = available_drivers()
        saved_driver = sql.get("driver", "")
        # 保存的驱动在本机不存在时，自动落到一个实际可用的驱动上
        if drivers and saved_driver not in drivers:
            saved_driver = drivers[0]
        v["sql_driver"].set(saved_driver or "ODBC Driver 17 for SQL Server")
        v["sql_server"].set(sql.get("server", ""))
        v["sql_port"].set(str(sql.get("port", 1433)))
        v["sql_database"].set(sql.get("database", ""))
        v["sql_auth"].set(sql.get("auth", "sql"))
        v["sql_user"].set(sql.get("user", ""))
        v["sql_password"].set(decrypt_secret(sql.get("password_enc", "")))
        v["sql_table"].set(sql.get("table", "dbo.MailAttachDetail"))
        v["sql_auto_create"].set(bool(sql.get("auto_create", True)))
        v["sql_truncate"].set(bool(sql.get("truncate_before", False)))

        ok, desc = pyodbc_ready()
        self.sql_hint.configure(text=("组件状态：" + desc) if ok else ("⚠ " + desc),
                                foreground=MUTED if ok else WARN)

        sched = cfg.get("schedule", {})
        v["sched_enabled"].set(bool(sched.get("enabled", False)))
        v["sched_interval"].set(str(sched.get("interval_hours", 1)))
        v["sched_workday"].set(bool(sched.get("workday_only", True)))
        v["sched_onstart"].set(bool(sched.get("run_on_start", False)))
        v["sched_quiet"].set(bool(sched.get("quiet_hours_enabled", False)))
        v["sched_quiet_start"].set(str(sched.get("quiet_start", "08:00")))
        v["sched_quiet_end"].set(str(sched.get("quiet_end", "20:00")))

        reply = cfg.get("autoreply", {})
        v["reply_enabled"].set(bool(reply.get("enabled", False)))
        v["reply_use_mail"].set(bool(reply.get("use_mail_account", True)))
        v["reply_host"].set(reply.get("smtp_host", "smtp.example.com"))
        v["reply_port"].set(str(reply.get("smtp_port", 465)))
        v["reply_ssl"].set(bool(reply.get("smtp_ssl", True)))
        v["reply_user"].set(reply.get("smtp_user", ""))
        v["reply_password"].set(decrypt_secret(reply.get("smtp_password_enc", "")))
        v["reply_from"].set(reply.get("from_name", "采购部自动收件"))
        v["reply_subject"].set(reply.get("subject", "已自动收取：{主题}"))
        v["reply_only_success"].set(bool(reply.get("only_excel_success", True)))
        v["reply_max"].set(str(reply.get("max_per_run", 50)))
        v["reply_interval"].set(str(reply.get("interval_seconds", 2)))
        self.reply_body_text.delete("1.0", "end")
        self.reply_body_text.insert("1.0", reply.get("body", ""))
        self._refresh_reply_preview()

    def _read_ui_config(self) -> dict:
        """从界面控件收集全部配置（深拷贝后逐项覆盖）。"""
        cfg = copy.deepcopy(self.cfg)
        v = self.vars

        mail = cfg.setdefault("mail", {})
        # 登录要素先清洗：口令尾部的换行会让 IMAP 的 LOGIN 命令整条失效，
        # 服务器地址里粘进 https:// 或网页端口则必然解析失败。
        raw_host = v["host"].get()
        host, port_hint, host_hint = normalize_host(raw_host)
        if host and host != raw_host.strip():
            v["host"].set(host)          # 界面上直接显示规范后的结果，避免用户以为自己填错了
            if hasattr(self, "logger"):
                self.logger.info(f"收件服务器已规范化：{raw_host.strip()} → {host}"
                                 + (f"（{host_hint}）" if host_hint else ""))
        port = parse_int(v["port"].get(), 993, 1, 65535)
        if port_hint and port_hint != port and host:
            if hasattr(self, "logger"):
                self.logger.info(f"服务器地址中带有端口 {port_hint}，已采用该端口")
            port = port_hint
            v["port"].set(str(port_hint))

        mail.update({
            "host": host,
            "port": port,
            "ssl": bool(v["ssl"].get()),
            "verify_cert": bool(v["verify_cert"].get()),
            "user": clean_text(v["user"].get()),
            "password_enc": encrypt_secret(clean_text(v["password"].get())),
            "folder": clean_text(v["folder"].get()) or "INBOX",
            "lookback_days": parse_int(v["lookback_days"].get(), 3, 1, 365),
            "max_mails": parse_int(v["max_mails"].get(), 300, 1, 50000),
            "max_attach_mb": parse_int(v["max_attach_mb"].get(), 50, 1, 2048),
            "use_domain_filter": bool(v["use_domain_filter"].get()),
            "supplier_domains": clean_text(v["supplier_domains"].get()),
            "use_subject_filter": bool(v["use_subject_filter"].get()),
            "subject_keywords": clean_text(v["subject_keywords"].get()),
        })

        parse = cfg.setdefault("parse", {})
        exts = []
        if v["ext_xlsx"].get():
            exts.append("xlsx")
        if v["ext_xlsm"].get():
            exts.append("xlsm")
        if v["ext_xls"].get():
            exts.append("xls")
        inv_exts = []
        if v["inv_pdf"].get():
            inv_exts.append("pdf")
        if v["inv_ofd"].get():
            inv_exts.append("ofd")
        if v["inv_img"].get():
            inv_exts.extend(["jpg", "jpeg", "png"])
        parse.update({
            "mode": v["mode"].get(),
            "header_row": parse_int(v["header_row"].get(), 1, 1, 50000),
            "data_start_row": parse_int(v["data_start_row"].get(), 2, 1, 50000),
            "col_start": (v["col_start"].get() or "A").strip().upper(),
            "col_end": (v["col_end"].get() or "").strip().upper(),
            "sheet_index": parse_int(v["sheet_index"].get(), 1, 1, 200),
            "header_keywords": v["header_keywords"].get().strip(),
            "column_map": self.column_map_text.get("1.0", "end").strip(),
            "file_exts": exts or ["xlsx", "xlsm", "xls"],
            "invoice_exts": inv_exts or ["pdf", "ofd", "jpg", "jpeg", "png"],
            "skip_empty_rows": bool(v["skip_empty_rows"].get()),
            "ffill_header": bool(v["ffill_header"].get()),
            "convert_serial_date": bool(v["convert_serial_date"].get()),
        })

        paths = cfg.setdefault("paths", {})
        for key in ("attach_dir", "out_dir", "log_dir", "dead_dir"):
            paths[key] = v[key].get().strip() or paths.get(key, "")

        sql = cfg.setdefault("sqlserver", {})
        sql.update({
            "enabled": bool(v["sql_enabled"].get()),
            "driver": v["sql_driver"].get().strip(),
            "server": v["sql_server"].get().strip(),
            "port": parse_int(v["sql_port"].get(), 1433, 1, 65535),
            "database": v["sql_database"].get().strip(),
            "auth": v["sql_auth"].get() or "sql",
            "user": v["sql_user"].get().strip(),
            "password_enc": encrypt_secret(v["sql_password"].get()),
            "table": v["sql_table"].get().strip() or "dbo.MailAttachDetail",
            "auto_create": bool(v["sql_auto_create"].get()),
            "truncate_before": bool(v["sql_truncate"].get()),
            "batch_size": 500,
        })

        sched = cfg.setdefault("schedule", {})
        sched.update({
            "enabled": bool(v["sched_enabled"].get()),
            "interval_hours": parse_int(v["sched_interval"].get(), 1, 1, 24),
            "workday_only": bool(v["sched_workday"].get()),
            "run_on_start": bool(v["sched_onstart"].get()),
            "quiet_hours_enabled": bool(v["sched_quiet"].get()),
            "quiet_start": clean_text(v["sched_quiet_start"].get()) or "08:00",
            "quiet_end": clean_text(v["sched_quiet_end"].get()) or "20:00",
        })

        reply = cfg.setdefault("autoreply", {})
        reply.update({
            "enabled": bool(v["reply_enabled"].get()),
            "use_mail_account": bool(v["reply_use_mail"].get()),
            "smtp_host": clean_text(v["reply_host"].get()) or "smtp.example.com",
            "smtp_port": parse_int(v["reply_port"].get(), 465, 1, 65535),
            "smtp_ssl": bool(v["reply_ssl"].get()),
            "smtp_user": clean_text(v["reply_user"].get()),
            "smtp_password_enc": encrypt_secret(clean_text(v["reply_password"].get())),
            "from_name": clean_text(v["reply_from"].get()) or "采购部自动收件",
            "subject": clean_text(v["reply_subject"].get()) or "已自动收取：{主题}",
            "body": self.reply_body_text.get("1.0", "end").rstrip("\n") + "\n",
            "only_excel_success": bool(v["reply_only_success"].get()),
            "max_per_run": parse_int(v["reply_max"].get(), 50, 1, 500),
            "interval_seconds": parse_int(v["reply_interval"].get(), 2, 0, 30),
        })
        return cfg

    def _save_config_from_ui(self, notify: bool = False) -> None:
        self.cfg = self._read_ui_config()
        save_config(self.cfg)
        if notify:
            messagebox.showinfo("保存成功", "配置已保存，下次启动自动回填。")

    # ---------------------------------------------------------------- 配置备份
    def _export_config(self) -> None:
        """把整套配置导出成一个文件，供备份或换电脑迁移。"""
        # 先把界面上还没保存的改动读进 self.cfg，否则导出的会是上一次保存的旧值
        try:
            self.cfg = self._read_ui_config()
        except Exception as exc:
            messagebox.showerror("导出失败", f"读取当前界面配置时出错：\n{exc}")
            return

        payload = {
            "_meta": {
                "tool": APP_NAME,
                "tool_en": APP_NAME_EN,
                "version": APP_VERSION,
                "build": APP_BUILD,
                "exported_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "note": "含邮箱与数据库账号的口令混淆串，请妥善保管，勿外传。",
            },
            # 目录设置不外带：那是本机的绝对路径，换台电脑必然对不上
            "config": {k: v for k, v in self.cfg.items() if k != "paths"},
        }

        default_name = "配置备份_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".json"
        path = filedialog.asksaveasfilename(
            title="导出配置",
            defaultextension=".json",
            initialfile=default_name,
            filetypes=[("配置文件", "*.json"), ("所有文件", "*.*")],
        )
        if not path:
            return
        try:
            Path(path).write_text(
                json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception as exc:
            messagebox.showerror("导出失败", f"写入文件失败：\n{exc}")
            return

        messagebox.showinfo(
            "导出成功",
            f"配置已导出到：\n{path}\n\n"
            "文件里是邮箱、采集规则、输出归档、数据库、自动回复、定时执行这六组设置，\n"
            "换电脑后在本页点「导入配置」选它就行，不用再一项项重填。\n\n"
            "两点说明：\n"
            "· 附件目录、输出目录这些路径不会带过去，导入时按新电脑的位置重建；\n"
            "· 邮箱与数据库口令存的是混淆串，不是明文，但仍请别随手外传这个文件。",
        )

    def _import_config(self) -> None:
        """从导出的配置文件恢复设置。"""
        if self.worker and self.worker.is_alive():
            messagebox.showwarning(
                "请先停止采集",
                "当前正在采集，导入配置会改动邮箱与规则。\n"
                "请先点「停止采集」，等这一轮结束后再导入。")
            return

        path = filedialog.askopenfilename(
            title="导入配置",
            filetypes=[("配置文件", "*.json"), ("所有文件", "*.*")],
        )
        if not path:
            return

        try:
            raw = json.loads(Path(path).read_text(encoding="utf-8"))
        except Exception as exc:
            messagebox.showerror(
                "导入失败",
                f"这个文件读不出配置：\n{exc}\n\n"
                "请选择由本程序「导出配置」生成的文件。")
            return

        # 兼容两种写法：带 _meta 的备份文件，或者直接拿 data/config.json 来导入
        if not isinstance(raw, dict):
            messagebox.showerror("导入失败", "文件内容不是配置格式。")
            return
        incoming = raw.get("config")
        if not isinstance(incoming, dict):
            incoming = raw
        meta = raw.get("_meta") if isinstance(raw.get("_meta"), dict) else {}

        # 只认本程序认识的配置段，空文件直接拒绝
        known = [k for k in ("mail", "parse", "sqlserver", "autoreply", "schedule") if k in incoming]
        if not known:
            messagebox.showerror(
                "导入失败",
                "文件里没有找到邮箱、采集规则等配置内容，可能不是本程序导出的备份。")
            return

        when = meta.get("exported_at") or "未标注"
        ver = meta.get("version") or "未标注"
        if not messagebox.askyesno(
            "确认导入",
            f"即将用这份配置覆盖当前设置。\n\n"
            f"导出时间：{when}\n"
            f"导出时的版本：{ver}\n"
            f"包含：{'、'.join(known)}（共 {len(known)} 组）\n\n"
            "当前界面上填的对应设置都会被替换，替换后立即生效。继续吗？",
            icon="warning",
        ):
            return

        try:
            merged = import_config_data(incoming)
            save_config(merged)
            self.cfg = merged
            self._load_config_to_ui()
            # 定时器不跟界面走，得单独告诉它新设置；这里不弹「定时已启用」那个框，
            # 导入本身已经给过一次提示了，再弹一次会显得啰嗦。
            self.scheduler.update(merged["schedule"])
            self._tick_schedule_label()
        except Exception as exc:
            messagebox.showerror("导入失败", f"写入配置时出错：\n{exc}")
            return

        messagebox.showinfo(
            "导入成功",
            "配置已导入并保存，各页签的输入框都已回填成导入的值。\n\n"
            "建议做两件事确认可用：\n"
            "1. 到「邮箱配置」页点一次「测试连接」，确认新电脑能连上邮箱；\n"
            "2. 到「输出与归档」页看一眼附件目录、输出目录是否合适，"
            "这两个路径按本机默认位置生成，可按需改。",
        )

    def _browse_dir(self, key: str) -> None:
        current = self.vars[key].get() or str(Path.cwd())
        chosen = filedialog.askdirectory(title="选择目录", initialdir=current)
        if chosen:
            self.vars[key].set(Path(chosen).as_posix())

    # ================================================================ 自动回复
    def _build_page_reply(self) -> None:
        page = self.page_reply
        page.columnconfigure(0, weight=3)
        page.columnconfigure(1, weight=2)
        page.rowconfigure(0, weight=1)

        # ---------------- 左：发信设置
        left = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        left.grid(row=0, column=0, sticky="nsew", padx=(8, 6), pady=8)
        box = ttk.Frame(left, style="Card.TFrame")
        box.pack(fill="both", expand=True, padx=18, pady=14)
        box.columnconfigure(1, weight=1)
        box.columnconfigure(3, weight=0)

        ttk.Label(box, text="附件收取成功后自动回复", style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=5, sticky="w")
        ttk.Label(box, text="对方发来的附件确实收下了，就自动回一封确认，省得供应商反复打电话问",
                  style="Hint.TLabel").grid(row=1, column=0, columnspan=5, sticky="w", pady=(2, 12))

        v = self.vars
        v["reply_enabled"] = tk.BooleanVar(value=False)
        v["reply_use_mail"] = tk.BooleanVar(value=True)
        v["reply_host"] = tk.StringVar(value="smtp.example.com")
        v["reply_port"] = tk.StringVar(value="465")
        v["reply_ssl"] = tk.BooleanVar(value=True)
        v["reply_user"] = tk.StringVar()
        v["reply_password"] = tk.StringVar()
        v["reply_from"] = tk.StringVar(value="采购部自动收件")
        v["reply_subject"] = tk.StringVar(value="已自动收取：{主题}")
        v["reply_only_success"] = tk.BooleanVar(value=True)
        v["reply_max"] = tk.StringVar(value="50")
        v["reply_interval"] = tk.StringVar(value="2")

        self._check(box, "启用自动回复", v["reply_enabled"], row=2, columnspan=5, pady=(0, 10))

        ttk.Label(box, text="发信服务器", style="Card.TLabel").grid(
            row=3, column=0, sticky="e", padx=(4, 8), pady=4)
        ttk.Entry(box, textvariable=v["reply_host"], width=24).grid(
            row=3, column=1, sticky="we", padx=(0, 8), pady=4)
        ttk.Label(box, text="端口", style="Card.TLabel").grid(row=3, column=2, sticky="e", padx=(0, 6))
        ttk.Entry(box, textvariable=v["reply_port"], width=7).grid(
            row=3, column=3, sticky="w", pady=4)
        self._check(box, "SSL", v["reply_ssl"], row=3, col=4, columnspan=1, padx=(8, 0))

        self._check(box, "复用收件账号与口令发信（推荐，不用另配一套）", v["reply_use_mail"],
                    row=4, columnspan=5, pady=(8, 4))

        ttk.Label(box, text="发信账号", style="Card.TLabel").grid(
            row=5, column=0, sticky="e", padx=(4, 8), pady=4)
        ttk.Entry(box, textvariable=v["reply_user"], width=24).grid(
            row=5, column=1, sticky="we", padx=(0, 8), pady=4)
        ttk.Label(box, text="口令", style="Card.TLabel").grid(row=5, column=2, sticky="e", padx=(0, 6))
        ttk.Entry(box, textvariable=v["reply_password"], width=16, show="*").grid(
            row=5, column=3, columnspan=2, sticky="we", pady=4)

        ttk.Label(box, text="发件人显示名", style="Card.TLabel").grid(
            row=7, column=0, sticky="e", padx=(4, 8), pady=4)
        ttk.Entry(box, textvariable=v["reply_from"], width=24).grid(
            row=7, column=1, sticky="we", padx=(0, 8), pady=4)

        self._check(box, "仅当附件确实收取成功才回复（没有附件、解析失败都不回）",
                    v["reply_only_success"], row=8, columnspan=5, pady=(10, 4))

        limit = ttk.Frame(box, style="Card.TFrame")
        limit.grid(row=9, column=0, columnspan=5, sticky="w", pady=(4, 0))
        ttk.Label(limit, text="单轮最多回复", style="Card.TLabel").pack(side="left", padx=(4, 6))
        ttk.Spinbox(limit, from_=1, to=500, textvariable=v["reply_max"], width=5).pack(side="left")
        ttk.Label(limit, text="封，每封间隔", style="Card.TLabel").pack(side="left", padx=(10, 6))
        ttk.Spinbox(limit, from_=0, to=30, textvariable=v["reply_interval"], width=5).pack(side="left")
        ttk.Label(limit, text="秒", style="Card.TLabel").pack(side="left", padx=(4, 0))

        btn = ttk.Frame(box, style="Card.TFrame")
        btn.grid(row=10, column=0, columnspan=5, sticky="w", pady=(12, 0))
        ttk.Button(btn, text="保存设置", style="Primary.TButton",
                   command=self._save_reply_config).pack(side="left", padx=4)
        self.reply_test_btn = ttk.Button(btn, text="发送测试邮件", style="Ghost.TButton",
                                        command=self._test_reply)
        self.reply_test_btn.pack(side="left", padx=8)

        # 回执预览：把「对方会看到什么」摆出来，右边改什么这里就跟着变
        box.rowconfigure(11, weight=1)
        prev = tk.Frame(box, bg="#F1F5FB", highlightthickness=1, highlightbackground="#CBD8EA")
        prev.grid(row=11, column=0, columnspan=5, sticky="nsew", padx=4, pady=(12, 0))
        phead = tk.Frame(prev, bg="#F1F5FB")
        phead.pack(fill="x", padx=12, pady=(7, 2))
        tk.Label(phead, text="对方收到的回执大概长这样", bg="#F1F5FB", fg=PRIMARY,
                 font=(FONT, 9, "bold"), anchor="w").pack(side="left")
        tk.Label(phead, text="测试信会发到你自己邮箱", bg="#F1F5FB", fg=MUTED,
                 font=(FONT, 8), anchor="e").pack(side="right")
        self.reply_preview = tk.Label(
            prev, text="", bg="#F1F5FB", fg="#44546A", font=(FONT, 9), justify="left",
            anchor="nw", wraplength=400)
        self.reply_preview.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        self._preview_job: str | None = None

        # ---------------- 右：回复内容
        right = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        right.grid(row=0, column=1, sticky="nsew", padx=(0, 8), pady=8)
        box2 = ttk.Frame(right, style="Card.TFrame")
        box2.pack(fill="both", expand=True, padx=18, pady=14)

        ttk.Label(box2, text="回复内容（可自定义）", style="CardTitle.TLabel").pack(anchor="w")
        ttk.Label(box2, text="占位符会替换成这封邮件的实际信息", style="Hint.TLabel").pack(
            anchor="w", pady=(2, 10))

        ttk.Label(box2, text="主题", style="Card.TLabel").pack(anchor="w", padx=2)
        ttk.Entry(box2, textvariable=v["reply_subject"]).pack(fill="x", padx=2, pady=(2, 10))

        ttk.Label(box2, text="正文", style="Card.TLabel").pack(anchor="w", padx=2)
        body_frame = ttk.Frame(box2, style="Card.TFrame")
        body_frame.pack(fill="both", expand=True, padx=2, pady=(2, 8))
        self.reply_body_text = tk.Text(body_frame, height=8, wrap="word", relief="solid", bd=1,
                                       bg="white", fg=TEXT, font=(FONT, 10), padx=8, pady=6)
        body_bar = ttk.Scrollbar(body_frame, orient="vertical", command=self.reply_body_text.yview)
        self.reply_body_text.configure(yscrollcommand=body_bar.set)
        body_bar.pack(side="right", fill="y")
        self.reply_body_text.pack(side="left", fill="both", expand=True)

        ttk.Label(box2, text="可用占位符：{主题} {供应商} {发件人} {日期} {附件数}",
                  style="Hint.TLabel").pack(anchor="w", padx=2)

        guard = tk.Frame(box2, bg="#FFF7ED", highlightthickness=1, highlightbackground="#F5D0A9")
        guard.pack(fill="x", pady=(12, 0))
        tk.Label(guard, text="以下情况程序不会回复（防止刷屏与回环）", bg="#FFF7ED", fg="#B45309",
                 font=(FONT, 9, "bold"), anchor="w").pack(fill="x", padx=10, pady=(8, 2))
        tk.Label(guard, text="· 没收到附件、或附件全部解析失败\n"
                            "· 发件人是 noreply / postmaster / mailer-daemon\n"
                            "· 对方本身是自动回复或退信\n"
                            "· 同一封邮件已经回复过（台账记账）\n"
                            "· 本轮回复数已达上限",
                 bg="#FFF7ED", fg="#8A5A20", font=(FONT, 9), justify="left",
                 anchor="w").pack(fill="x", padx=10, pady=(0, 8))

        # 主题/正文改一个字，左侧预览跟着变（300ms 合并，打字不卡）
        def _on_body_change(event=None):
            if self._preview_job:
                try:
                    self.after_cancel(self._preview_job)
                except Exception:
                    pass
            self._preview_job = self.after(300, self._refresh_reply_preview)

        self.vars["reply_subject"].trace_add("write", lambda *a: _on_body_change())
        self.reply_body_text.bind("<KeyRelease>", _on_body_change)
        self._refresh_reply_preview()

    def _refresh_reply_preview(self) -> None:
        """把占位符换成示例值，直观展示对方会收到什么（改一个字就跟着变）。"""
        self._preview_job = None
        try:
            subject = self.vars["reply_subject"].get()
            body = self.reply_body_text.get("1.0", "end").rstrip()
        except Exception:
            return
        sample = {"{主题}": "12月提货通知回函",
                  "{供应商}": "亿千电子",
                  "{发件人}": "亿千电子 <sales@yiqian.com>",
                  "{日期}": "2026-12-13",
                  "{附件数}": "2"}
        for key, val in sample.items():
            subject = subject.replace(key, val)
            body = body.replace(key, val)
        lines = [f"主题：{subject or '（未填写）'}", ""]
        paras = [p.strip().replace("\n", " ") for p in body.split("\n\n") if p.strip()]
        whole = "　".join(paras) if paras else "（正文为空）"
        if len(whole) > 62:
            whole = whole[:62] + "……"
        lines.append(whole)
        text = "\n".join(lines)
        try:
            self.reply_preview.configure(text=text)
        except Exception:
            pass

    # ================================================================ 定时执行
    def _build_page_schedule(self) -> None:
        page = self.page_schedule
        page.columnconfigure(0, weight=3)
        page.columnconfigure(1, weight=2)
        page.rowconfigure(0, weight=1)

        # ---------------- 左：定时参数
        left = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        left.grid(row=0, column=0, sticky="nsew", padx=(8, 6), pady=8)
        box = ttk.Frame(left, style="Card.TFrame")
        box.pack(fill="both", expand=True, padx=18, pady=16)
        box.columnconfigure(1, weight=1)

        ttk.Label(box, text="定时采集设置", style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(box, text="程序运行期间生效：到点自动采集、自动出清单，全程不需要人守着",
                  style="Hint.TLabel").grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 14))

        v = self.vars
        v["sched_enabled"] = tk.BooleanVar(value=False)
        v["sched_interval"] = tk.StringVar(value="1")
        v["sched_workday"] = tk.BooleanVar(value=True)
        v["sched_onstart"] = tk.BooleanVar(value=False)
        v["sched_quiet"] = tk.BooleanVar(value=False)
        v["sched_quiet_start"] = tk.StringVar(value="08:00")
        v["sched_quiet_end"] = tk.StringVar(value="20:00")

        ttk.Checkbutton(box, text="启用定时采集", variable=v["sched_enabled"],
                        command=self._on_schedule_toggle).grid(
            row=2, column=0, columnspan=3, sticky="w", pady=(0, 8))

        ttk.Label(box, text="执行间隔", style="Card.TLabel").grid(
            row=3, column=0, sticky="e", padx=(4, 8), pady=5)
        interval_box = ttk.Frame(box, style="Card.TFrame")
        interval_box.grid(row=3, column=1, columnspan=2, sticky="w")
        ttk.Spinbox(interval_box, from_=1, to=24, textvariable=v["sched_interval"],
                    width=5).pack(side="left")
        ttk.Label(interval_box, text="  小时一次（1-24，默认 1 小时）",
                  style="Card.TLabel").pack(side="left")

        ttk.Checkbutton(box, text="仅工作日运行（周一至周五，周末自动跳过）",
                        variable=v["sched_workday"]).grid(
            row=4, column=0, columnspan=3, sticky="w", pady=(8, 4))
        ttk.Checkbutton(box, text="程序启动后立即执行一次（适合早上开机补跑）",
                        variable=v["sched_onstart"]).grid(
            row=5, column=0, columnspan=3, sticky="w", pady=4)

        quiet_row = ttk.Frame(box, style="Card.TFrame")
        quiet_row.grid(row=6, column=0, columnspan=3, sticky="w", pady=(4, 0))
        ttk.Checkbutton(quiet_row, text="只在以下时段运行", variable=v["sched_quiet"]).pack(side="left")
        ttk.Entry(quiet_row, textvariable=v["sched_quiet_start"], width=7).pack(side="left", padx=(10, 4))
        ttk.Label(quiet_row, text="至", style="Card.TLabel").pack(side="left")
        ttk.Entry(quiet_row, textvariable=v["sched_quiet_end"], width=7).pack(side="left", padx=4)
        ttk.Label(quiet_row, text="（格式 08:00）", style="Hint.TLabel").pack(side="left")

        ttk.Separator(box, orient="horizontal").grid(
            row=7, column=0, columnspan=3, sticky="we", pady=(18, 12))

        self.sched_next_var = tk.StringVar(value="下次运行：—")
        self.sched_last_var = tk.StringVar(value="上次运行：本次启动后尚未执行")
        tk.Label(box, textvariable=self.sched_next_var, bg=CARD, fg=PRIMARY,
                 font=(FONT, 13, "bold"), anchor="w").grid(
            row=8, column=0, columnspan=3, sticky="w", padx=4)
        ttk.Label(box, textvariable=self.sched_last_var, style="Hint.TLabel").grid(
            row=9, column=0, columnspan=3, sticky="w", padx=4, pady=(4, 0))

        btn = ttk.Frame(box, style="Card.TFrame")
        btn.grid(row=11, column=0, columnspan=3, sticky="w", pady=(16, 0))
        ttk.Button(btn, text="应用设置", style="Primary.TButton",
                   command=self._apply_schedule).pack(side="left", padx=4)
        ttk.Button(btn, text="立即执行一次", style="Ghost.TButton",
                   command=lambda: self._start_collect(scheduled=False)).pack(side="left", padx=8)

        preset = ttk.Frame(box, style="Card.TFrame")
        preset.grid(row=10, column=0, columnspan=3, sticky="w", pady=(12, 0))
        ttk.Label(preset, text="常用节奏", style="Card.TLabel").pack(side="left", padx=(4, 8))
        for text, hours, quiet in (("每小时 · 工作日 · 8-20 点", 1, True),
                                   ("每 2 小时 · 工作日 · 全天", 2, False),
                                   ("每天一次 · 工作日", 24, False)):
            ttk.Button(preset, text=text, style="Ghost.TButton",
                       command=lambda h=hours, q=quiet: self._preset_schedule(h, q)).pack(
                side="left", padx=3)
        ttk.Label(box, text="点了只是把参数填好，再点「应用设置」生效",
                  style="Hint.TLabel").grid(row=12, column=0, columnspan=3, sticky="w",
                                            padx=4, pady=(6, 0))

        # 判定速查：一句话说清什么情况会跳过（放在按钮下方，不占额外高度）
        box.rowconfigure(13, weight=1)
        tip = tk.Frame(box, bg=CARD)
        tip.grid(row=13, column=0, columnspan=3, sticky="new", padx=4, pady=(14, 0))
        tk.Label(tip, text="到点自动采集；上一轮没跑完、周末、下班后、程序没开，都会跳过这一轮。"
                          "手动点「开始采集」不受任何限制。",
                 bg=CARD, fg=MUTED, font=(FONT, 9), anchor="w", justify="left",
                 wraplength=420).pack(fill="x")

        # ---------------- 右：机制说明
        right = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        right.grid(row=0, column=1, sticky="nsew", padx=(0, 8), pady=8)
        box2 = ttk.Frame(right, style="Card.TFrame")
        box2.pack(fill="both", expand=True, padx=18, pady=16)
        ttk.Label(box2, text="自动执行时怎么跑", style="CardTitle.TLabel").pack(anchor="w")
        tips = (
            "① 到点自动采集，不弹窗打扰，过程写进「运行监控」的日志\n"
            "② 结果照常生成清单、照常归档附件，规则与手动采集完全一致\n"
            "③ 上一轮还没跑完就跳过本轮，不会排队堆积\n"
            "④ 只认周一至周五；法定节假日、调休无法自动识别，请手动停用\n"
            "⑤ 本机睡眠/休眠期间不执行，唤醒后按时间差补跑一次\n"
            "⑥ 关掉窗口即停止；想长期无人值守，见「使用说明」页第 4 条"
        )
        ttk.Label(box2, text=tips, style="Hint.TLabel", justify="left").pack(
            anchor="w", pady=(10, 14))

        badge = tk.Frame(box2, bg="#EEF4FB", highlightthickness=1, highlightbackground="#DCE7F5")
        badge.pack(fill="x", pady=(4, 10))
        tk.Label(badge, text="推荐用法", bg="#EEF4FB", fg=PRIMARY, font=(FONT, 10, "bold"),
                 anchor="w").pack(fill="x", padx=12, pady=(9, 2))
        tk.Label(badge, text="间隔 1 小时 + 仅工作日 + 08:00 至 20:00，\n"
                            "既不打扰下班时间，也不会漏掉当天回函。",
                 bg="#EEF4FB", fg="#4A6584", font=(FONT, 9), justify="left",
                 anchor="w").pack(fill="x", padx=12, pady=(0, 10))

        ttk.Label(box2, text=f"用起来有问题？技术支持微信 {TECH_WECHAT}",
                  style="Hint.TLabel").pack(anchor="w", pady=(6, 0))

        startup = tk.Frame(box2, bg="#F7FAFD", highlightthickness=1, highlightbackground="#DCE7F5")
        startup.pack(fill="x", pady=(14, 0))
        tk.Label(startup, text="开机自启（想彻底无人值守）", bg="#F7FAFD", fg=PRIMARY_DARK,
                 font=(FONT, 10, "bold"), anchor="w").pack(fill="x", padx=12, pady=(9, 2))
        tk.Label(startup, text="① Win+R 输入 shell:startup 回车\n"
                              "② 把程序的快捷方式拖进打开的文件夹\n"
                              "③ 勾上「启用定时采集」和「启动后立即执行一次」",
                 bg="#F7FAFD", fg="#4A6584", font=(FONT, 9), justify="left",
                 anchor="w").pack(fill="x", padx=12, pady=(0, 10))
        ttk.Label(box2, text="运行机不要设自动睡眠，否则到点也不会执行。",
                  style="Hint.TLabel").pack(anchor="w", pady=(8, 0))

    # ================================================================ 使用说明
    def _build_page_help(self) -> None:
        page = self.page_help
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=1)

        holder = tk.Frame(page, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        holder.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        box = ttk.Frame(holder, style="Card.TFrame")
        box.pack(fill="both", expand=True, padx=18, pady=14)

        top = ttk.Frame(box, style="Card.TFrame")
        top.pack(fill="x")
        ttk.Label(top, text="使用说明与定制服务", style="CardTitle.TLabel").pack(side="left")
        self.update_btn = ttk.Button(top, text="检查更新", style="Ghost.TButton",
                                     command=self._check_update)
        self.update_btn.pack(side="right", padx=(6, 0))
        ttk.Button(top, text="访问官网 ↗", style="Primary.TButton",
                   command=self._open_website).pack(side="right")
        # 配置备份：导入导出是整套操作，不属于任何单一页签，放这里最顺手
        ttk.Button(top, text="导入配置", style="Ghost.TButton",
                   command=self._import_config).pack(side="right", padx=(14, 6))
        ttk.Button(top, text="导出配置", style="Ghost.TButton",
                   command=self._export_config).pack(side="right")
        ttk.Label(box, text=f"当前版本 {APP_VERSION}｜照着做就行，不需要懂邮件协议，也不用手写代码",
                  style="Hint.TLabel").pack(anchor="w", pady=(4, 10))

        text = tk.Text(box, wrap="word", relief="flat", bg="white", fg=TEXT,
                       font=(FONT, 10), padx=16, pady=12, spacing1=2, spacing3=4,
                       cursor="arrow")
        bar = ttk.Scrollbar(box, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        text.pack(side="left", fill="both", expand=True)

        text.tag_configure("h1", font=(FONT, 12, "bold"), foreground=PRIMARY,
                           spacing1=6, spacing3=6)
        text.tag_configure("h2", font=(FONT, 10, "bold"), foreground=PRIMARY_DARK,
                           spacing1=10, spacing3=4)
        text.tag_configure("body", font=(FONT, 10), spacing3=4)
        text.tag_configure("note", font=(FONT, 9), foreground=MUTED)
        text.tag_configure("hl", font=(FONT, 10, "bold"), foreground="#B45309")
        text.tag_configure("contact", font=(FONT, 10, "bold"), foreground=PRIMARY,
                           spacing1=2, spacing3=2)

        blocks: list[tuple[str, str]] = [
            ("h1", "一、三步就能跑起来"),
            ("body", "①邮箱配置页：填收件服务器（如 imap.example.com）、端口 993、"
                     "邮箱账号与口令，勾选「使用 SSL/TLS」，点「测试连接」看到"
                     "「连接成功，共 N 封邮件」就说明通了。"),
            ("body", "②采集规则页：填表头所在行号、数据起始行号、起始列与结束列；"
                     "不确定就选「自动探测表头」，程序会拿「料号、数量、交期」等关键词自己找。"
                     "右下角还能勾选是否收取发票类附件（PDF / OFD / 图片）。"),
            ("body", "③运行监控页：点「开始采集」。采完自动弹出统计，并在输出目录生成一张总清单。"),
            ("note", "能采两类东西：① 带数据的 Excel 表格（解析成明细行）；"
                     "② 供应商发来的发票（PDF/OFD/图片，只归档并登记进「发票附件」表，不做识别）。"),
            ("note", "提示：口令从网页或微信复制过来时，结尾可能带看不见的换行，"
                     "程序会自动清掉；收件服务器只填主机名，粘成 https:// 网页地址也会自动纠正。"),

            ("h1", "二、每天怎么用"),
            ("body", "手动：上班点一次「开始采集」，几十秒出结果。"),
            ("body", "自动：到「定时执行」页勾上「启用定时采集」，默认每小时跑一次、只在工作日跑；"
                     "再勾「只在 08:00 至 20:00 运行」，下班时间就不会自动跑。"),
            ("body", "补历史：换电脑或换模板后，点「从归档目录重建清单」，不用重新连邮箱，"
                     "拿已归档的附件重新解析一遍即可。"),
            ("note", "重复采集不会重复入表：台账按「邮件 Message-ID + 附件哈希」双判据去重，"
                     "同一封邮件采十次结果一样。"),

            ("h1", "三、自动回复（可选）"),
            ("body", "到「自动回复」页勾上「启用自动回复」，附件确实收取成功后，程序会自动给发件人回一封确认信，"
                     "省得供应商反复打电话问「收到没有」。"),
            ("body", "主题与正文都能改，正文里可用 {主题} {供应商} {发件人} {日期} {附件数} 占位符，"
                     "发送时会替换成这封邮件的实际信息。"),
            ("body", "发信默认复用收件账号与口令，不用另配一套；也有专用 SMTP 账号的选项。"
                     "配好先点「发送测试邮件」，收到测试信再启用。"),
            ("note", "程序不会回复这些：没收到附件的、对方是 noreply/postmaster 这类机器号的、"
                     "对方本身是自动回复或退信的、同一封已经回过的。这样才不会两台机器互相回个没完。"),

            ("h1", "四、定时执行的边界（先说清楚）"),
            ("body", "只认周一至周五。春节、国庆等法定节假日与调休无法离线判断，"
                     "放假前请到「定时执行」页把勾去掉，上班第一天再勾回来。"),
            ("body", "定时器在程序运行期间生效：窗口关掉就停。电脑睡眠期间不执行，唤醒后按时间差补跑一次。"),
            ("body", "自动执行时一律不弹窗，结果写进「运行监控」的日志；有异常附件会进清单的「异常待核」表。"),

            ("h1", "五、想长期无人值守跑"),
            ("body", "把程序快捷方式放进「启动」文件夹（Win+R 输入 shell:startup 回车，把快捷方式拖进去），"
                     "开机自动运行；再勾上「启用定时采集」和「程序启动后立即执行一次」。"),
            ("body", "运行机不要设自动睡眠；如需长期后台跑，建议单独找一台办公电脑或虚拟机承载，"
                     "并给目录设好权限——口令混淆保存在本机配置里，防的是肩窥，不是专业攻击。"),

            ("h1", "六、换电脑怎么搬配置"),
            ("body", "到本页右上角点「导出配置」，会生成一个「配置备份_日期_时间.json」，"
                     "里面装着邮箱、采集规则、输出归档、数据库、自动回复、定时执行这六组设置。"),
            ("body", "新电脑装好程序后，同样点右上角「导入配置」选中这个文件，确认后各页的输入框自动回填，"
                     "不用再一项项重填；导入完成后点一次「测试连接」核对账号即可。"),
            ("note", "附件目录、输出目录这类路径不会跟着搬——那是老电脑上的绝对路径，"
                     "搬过去只会指向不存在的文件夹。导入时按新电脑的位置重新生成，需要的话再手动改。"),
            ("note", "备份文件里的邮箱与数据库口令是混淆存放的，不是明文，但仍请当作敏感文件保管，别随手外传。"),

            ("h1", "七、接受企业定制"),
            ("body", "这套工具是按贵司「供应商回函收集」场景做的通用版。以下都能按需定制，"
                     "界面、字段、流程都可以改成你们习惯的样子："),
            ("body", "· 字段与模板适配：不同供应商的表格格式差异大，可做多模板自动识别与专属映射；"),
            ("body", "· 发票识别：从 PDF / OFD 电子发票里提取发票号码、金额、税额、开票方，自动做进项台账与查重；"),
            ("body", "· 多邮箱汇总：多个采购邮箱、多个文件夹（含子文件夹）合并采集，按业务员分组；"),
            ("body", "· 系统对接：写入 SQL Server / MySQL / 用友 / 金蝶 / SRM / ERP，或反向从系统取采购单号核对；"),
            ("body", "· 提醒与推送：采集完成推送企业微信/钉钉、缺料预警、逾期未回函自动催办；"),
            ("body", "· 交付形式：打包成免安装 exe、做开机自启、配 Windows 计划任务、部署到内网服务器；"),
            ("body", "· 培训与陪跑：给采购、财务团队做一次实操培训，含操作手册与常见问题答疑。"),
            ("note", "定制按实际工作量评估，先做需求沟通再报价；标准版功能不收费、可自由使用。"),

            ("h1", "八、技术支持"),
            ("contact", f"当前版本：{APP_VERSION}（{APP_BUILD}）"),
            ("contact", f"开发单位：{VENDOR_NAME}"),
            ("contact", f"开发者：{DEVELOPER}"),
            ("contact", f"服务电话：{SERVICE_TEL}"),
            ("contact", f"技术支持微信：{TECH_WECHAT}（可加微信直接发截图）"),
            ("contact", f"官方网站：{WEBSITE}（本页右上角「访问官网」可直接打开）"),
            ("note", f"报问题时请附上：现象截图、logs 目录下当天的日志、以及出问题的那封邮件主题，"
                     f"定位会快很多。想知道有没有新版本，点本页右上角「检查更新」。"),
        ]
        for tag, content in blocks:
            text.insert("end", content + "\n", tag)
        text.configure(state="disabled")

    # ================================================================ 动作
    def _test_mail(self) -> None:
        self.cfg = self._read_ui_config()
        save_config(self.cfg)
        cfg = copy.deepcopy(self.cfg)
        cfg["mail"]["password"] = decrypt_secret(cfg["mail"].get("password_enc", ""))

        self.test_mail_btn.configure(state="disabled", text="测试中…")
        self.status_var.set("正在测试邮箱连接…")

        def job():
            from mail_engine import ImapCollector
            collector = ImapCollector(cfg["mail"], self.logger)
            try:
                msg = collector.test_connection()
                self._ui(self._info, "连接成功", msg)
            except Exception as exc:
                self._ui(self._warn, "连接失败", str(exc))
            finally:
                self._ui(lambda: self.test_mail_btn.configure(state="normal", text="测试连接"))
                self._ui(self.status_var.set, "就绪。")

        threading.Thread(target=job, name="TestMail", daemon=True).start()

    def _test_sql(self) -> None:
        self.cfg = self._read_ui_config()
        save_config(self.cfg)
        cfg = copy.deepcopy(self.cfg["sqlserver"])
        cfg["password"] = decrypt_secret(cfg.get("password_enc", ""))

        self.test_sql_btn.configure(state="disabled", text="测试中…")
        self.status_var.set("正在测试 SQL Server 连接…")

        def job():
            try:
                msg = SqlServerSink(cfg, self.logger).test()
                self._ui(self._info, "SQL Server", msg)
            except SqlSinkError as exc:
                self._ui(self._warn, "SQL Server 连接失败", str(exc))
            except Exception as exc:
                self._ui(self._warn, "SQL Server 连接失败", repr(exc))
            finally:
                self._ui(lambda: self.test_sql_btn.configure(state="normal", text="测试 SQL 连接"))
                self._ui(self.status_var.set, "就绪。")

        threading.Thread(target=job, name="TestSql", daemon=True).start()

    # ================================================================ 定时
    def _on_schedule_toggle(self) -> None:
        """勾选状态一变就先给个反馈，别让人盯着旧文字发愣。"""
        enabled = bool(self.vars["sched_enabled"].get())
        self.sched_next_var.set("下次运行：点「应用设置」后生效" if enabled else "定时采集未启用")

    def _apply_schedule(self) -> None:
        self.cfg = self._read_ui_config()
        save_config(self.cfg)
        self.scheduler.update(self.cfg["schedule"])
        self._tick_schedule_label()
        sched = self.cfg["schedule"]
        if sched["enabled"]:
            message = (self.scheduler.describe_next() + "\n\n"
                       "程序运行期间到点自动采集，不弹窗；关掉窗口即停止。")
            if sched["workday_only"]:
                message += "\n法定节假日与调休不会自动识别，放假前请先取消勾选。"
            messagebox.showinfo("定时已启用", message)
            self.logger.ok(f"定时采集已启用：每 {self.scheduler.interval_hours} 小时一次"
                           + ("，仅工作日" if self.scheduler.workday_only else "")
                           + ("，限定时段" if self.scheduler.quiet_enabled else ""))
        else:
            messagebox.showinfo("定时已停用", "定时采集已关闭，仍可手动点「开始采集」。")
            self.logger.info("定时采集已停用")

    def _preset_schedule(self, hours: int, quiet: bool) -> None:
        """常用节奏一键填好，不直接启用——让用户看清参数再点「应用设置」。"""
        self.vars["sched_interval"].set(str(hours))
        self.vars["sched_workday"].set(True)
        self.vars["sched_quiet"].set(quiet)
        if quiet:
            self.vars["sched_quiet_start"].set("08:00")
            self.vars["sched_quiet_end"].set("20:00")
        self.status_var.set("已填入常用节奏，点「应用设置」后生效")

    def _can_run_now(self) -> bool:
        return not (self.worker and self.worker.is_alive())

    def _scheduled_collect(self) -> None:
        """定时器线程的回调：切回主线程启动采集，走静默模式。"""
        self._ui(self._start_collect, True)

    def _tick_schedule_label(self) -> None:
        try:
            sched = getattr(self, "scheduler", None)
            if sched is not None:
                self.sched_next_var.set(sched.describe_next())
                self.sched_last_var.set(sched.describe_last())
        except Exception:
            pass
        self.after(1000, self._tick_schedule_label)

    # ================================================================ 自动回复
    def _save_reply_config(self) -> None:
        self.cfg = self._read_ui_config()
        save_config(self.cfg)
        if self.cfg["autoreply"]["enabled"]:
            self.logger.ok("自动回复已启用：附件收取成功后会给发件人回一封确认")
            messagebox.showinfo("已保存",
                                "自动回复已启用。\n\n"
                                "下次采集时，附件确实收到并归档后，程序会自动给发件人回一封确认信；\n"
                                "没收到附件、对方是自动回复或退信、已经回过的，都不会重复发。")
        else:
            messagebox.showinfo("已保存", "自动回复当前为关闭状态，采集照常进行。")

    def _test_reply(self) -> None:
        cfg = self._read_ui_config()
        reply = cfg["autoreply"]
        account = (clean_text(cfg["mail"].get("user")) if reply["use_mail_account"]
                   else clean_text(reply.get("smtp_user")) or clean_text(cfg["mail"].get("user")))
        if not account:
            messagebox.showwarning("缺少发信账号",
                                   "请先到「邮箱配置」页填好邮箱账号；\n"
                                   "或在本页取消勾选「复用收件账号」并单独填写发信账号。")
            return

        mail_cfg = dict(cfg["mail"])
        mail_cfg["password"] = decrypt_secret(mail_cfg.get("password_enc", ""))

        self.reply_test_btn.configure(state="disabled", text="发送中…")
        self.status_var.set("正在发送测试邮件…")

        def job():
            try:
                msg = AutoReplier(reply, mail_cfg, None, self.logger).send_test(account)
                self._ui(self._info, "测试成功", msg)
            except Exception as exc:
                self._ui(self._warn, "测试失败",
                         f"{exc}\n\n常见原因：\n"
                         "① 端口不对——465 要勾 SSL，587 请取消 SSL；\n"
                         "② 企业邮箱要求「客户端专用密码」而不是网页登录密码；\n"
                         "③ SMTP 服务未开通，需找 IT 开通。\n\n"
                         f"如需协助：技术支持微信 {TECH_WECHAT}")
            finally:
                self._ui(lambda: self.reply_test_btn.configure(state="normal", text="发送测试邮件"))
                self._ui(self.status_var.set, "就绪。")

        threading.Thread(target=job, name="TestReply", daemon=True).start()

    # ================================================================ 官网与更新
    def _open_website(self) -> None:
        try:
            webbrowser.open(WEBSITE_URL)
            self.logger.info(f"已在浏览器打开官网：{WEBSITE_URL}")
        except Exception as exc:
            messagebox.showwarning("打开失败", f"没能调起浏览器，请手动访问：\n{WEBSITE_URL}\n\n{exc}")

    def _check_update(self) -> None:
        self.update_btn.configure(state="disabled", text="检查中…")
        self.status_var.set("正在检查更新…")

        def job():
            result = check_for_update(APP_BUILD, APP_VERSION, UPDATE_URLS)
            self._ui(self._show_update_result, result)

        threading.Thread(target=job, name="CheckUpdate", daemon=True).start()

    def _show_update_result(self, result: dict) -> None:
        self.update_btn.configure(state="normal", text="检查更新")
        self.status_var.set("就绪。")
        status = result.get("status")
        if status == "unknown":
            detail = (result.get("error") or "未知原因").strip()
            self.logger.warning(f"检查更新失败：{detail}")
            if messagebox.askyesno(
                    "暂时连不上更新服务器",
                    f"没能取到官网的版本清单。\n\n"
                    f"原因：{detail[:220]}\n\n"
                    f"清单地址：{UPDATE_URLS[0]}\n\n"
                    "可以先点「访问官网」自己看一眼最新版本。现在打开官网吗？"):
                self._open_website()
            return
        info = result.get("info") or {}
        if status == "newer":
            text = (f"发现新版本：{info.get('version') or '（未标注）'}"
                    f"{('（' + str(info.get('date')) + '）') if info.get('date') else ''}\n"
                    f"当前版本：{APP_VERSION}\n")
            if info.get("notes"):
                text += f"\n更新内容：\n{info['notes']}\n"
            self.logger.ok(f"发现新版本：{info.get('version')}")
            if messagebox.askyesno("发现新版本", text + "\n现在打开官网下载吗？"):
                webbrowser.open(site_url(info.get("url")) if info.get("url") else WEBSITE_URL)
        else:
            self.logger.ok("检查更新：已是最新版本")
            messagebox.showinfo("已是最新版本", f"当前版本 {APP_VERSION}，无需更新。")

    # ================================================================ 采集
    def _start_collect(self, scheduled: bool = False) -> None:
        if self.worker and self.worker.is_alive():
            if not scheduled:
                messagebox.showinfo("提示", "已有任务在运行，请先等待完成或点「停止」。")
            return
        self.cfg = self._read_ui_config()
        save_config(self.cfg)
        if not self.cfg["mail"].get("host") or not self.cfg["mail"].get("user"):
            if scheduled:
                self.logger.error("定时采集已跳过：邮箱配置不完整，请先在「邮箱配置」页填好并保存")
                self.status_var.set("定时采集跳过：邮箱配置不完整")
                return
            messagebox.showwarning("配置不完整", "请先在「邮箱配置」页填写收件服务器与邮箱账号。")
            self.notebook.select(self.page_mail)
            return

        self._silent_run = scheduled
        self.stop_event.clear()
        for label in self.stat_labels.values():
            label.configure(text="0")
        self._set_running(True)
        self.status_var.set("定时采集正在执行…" if scheduled else "正在采集…")
        self.logger.stage("定时任务触发采集" if scheduled else "手动触发采集")

        self.worker = threading.Thread(target=self._run_collect, name="Collect", daemon=True)
        self.worker.start()

    def _run_collect(self) -> None:
        service = CollectorService(self.cfg, self.logger, self.stop_event)

        def progress(text: str) -> None:
            self._ui(self.status_var.set, text)

        try:
            summary = service.run(progress)
            self._ui(self._apply_summary, summary, self._silent_run)
        except Exception as exc:
            self.logger.exception(f"采集任务异常终止：{exc}")
            if not self._silent_run:
                self._ui(self._warn, "采集失败", str(exc))
        finally:
            self._ui(self._set_running, False)
            self._ui(self.status_var.set, "就绪。")

    def _apply_summary(self, summary, silent: bool = False) -> None:
        self.stat_labels["mail"].configure(text=str(summary.mail_scanned))
        self.stat_labels["attach"].configure(text=str(summary.new_attachments))
        self.stat_labels["invoice"].configure(text=str(getattr(summary, "invoice_cnt", 0)))
        self.stat_labels["row"].configure(text=str(summary.row_cnt))
        self.stat_labels["bad"].configure(text=str(summary.bad_cnt),
                                         fg=ERR if summary.bad_cnt else PRIMARY)
        if summary.status == "failed":
            title = "采集失败"
        elif summary.bad_cnt:
            title = "采集完成（有异常）"
        else:
            title = "采集完成"
        text = (f"扫描邮件：{summary.mail_scanned} 封\n"
                f"新增附件：{summary.new_attachments} 个"
                f"（其中发票 {getattr(summary, 'invoice_cnt', 0)} 个）\n"
                f"合并行数：{summary.row_cnt} 行\n"
                f"异常文件：{summary.bad_cnt} 个\n")
        if getattr(summary, "replied_cnt", 0):
            text += f"自动回复：{summary.replied_cnt} 封\n"
        text += f"耗时：{summary.elapsed:.1f} 秒\n"
        if summary.excel_path:
            text += f"\n清单文件：\n{summary.excel_path}"
        if summary.sql_inserted:
            text += f"\n\n已写入 SQL Server：{summary.sql_inserted} 行"
        if summary.message:
            text += f"\n\n备注：{summary.message}"
        if summary.status != "ok" or summary.bad_cnt:
            text += f"\n\n【{title}】如需协助：技术支持微信 {TECH_WECHAT}，官网 {WEBSITE}"

        # 定时触发的轮次不弹窗：人不在电脑前，弹窗只会挡住界面、也没有意义
        if silent:
            brief = (f"定时采集结束｜{summary.status_cn}｜扫描 {summary.mail_scanned} 封，"
                     f"新增附件 {summary.new_attachments} 个，合并 {summary.row_cnt} 行，"
                     f"异常 {summary.bad_cnt} 个，耗时 {summary.elapsed:.1f} 秒")
            (self.logger.ok if summary.status == "ok" else self.logger.warning)(brief)
            if summary.excel_path:
                self.logger.info(f"清单：{summary.excel_path}")
            return

        if summary.status == "failed":
            messagebox.showerror(title, text)
        elif summary.bad_cnt:
            messagebox.showwarning(title, text)
        else:
            messagebox.showinfo(title, text)

    def _stop_collect(self) -> None:
        self.stop_event.set()
        self.status_var.set("正在停止…（当前邮件处理完即结束）")
        self.logger.warning("已发出停止指令")

    def _rebuild(self) -> None:
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("提示", "已有任务在运行。")
            return
        if not messagebox.askyesno("确认", "将从「附件归档目录」重新解析全部 Excel 并生成一张总清单。\n"
                                           "适合补历史数据，耗时取决于文件数量。继续吗？"):
            return
        self.cfg = self._read_ui_config()
        save_config(self.cfg)
        self.stop_event.clear()
        self._set_running(True)
        self.status_var.set("正在重建清单…")
        self.logger.stage("重建清单")

        def job():
            service = CollectorService(self.cfg, self.logger, self.stop_event)
            try:
                summary = service.rebuild_from_archive(self._ui_status)
                self._ui(self._apply_summary, summary)
            except Exception as exc:
                self.logger.exception(f"重建清单失败：{exc}")
                self._ui(self._warn, "重建失败", str(exc))
            finally:
                self._ui(self._set_running, False)
                self._ui(self.status_var.set, "就绪。")

        self.worker = threading.Thread(target=job, name="Rebuild", daemon=True)
        self.worker.start()

    def _ui_status(self, text: str) -> None:
        self._ui(self.status_var.set, text)

    def _clear_ledger(self) -> None:
        if not messagebox.askyesno("确认清空台账",
                                   "清空后会忘记「哪些邮件处理过」，下次采集会重新处理时间窗内的邮件，\n"
                                   "已归档的附件不会删除，但清单可能重复。\n\n确定清空吗？",
                                   icon="warning"):
            return
        cfg = self._read_ui_config()
        from ledger import Ledger
        try:
            Ledger(cfg["paths"]["ledger_path"]).clear_all()
            self.logger.ok("台账已清空")
            messagebox.showinfo("完成", "台账已清空。")
        except Exception as exc:
            messagebox.showerror("失败", str(exc))

    def _archive_logs(self) -> None:
        try:
            path = self.logger.archive()
        except Exception as exc:
            messagebox.showerror("归档失败", str(exc))
            return
        if not path:
            messagebox.showinfo("提示", "当前还没有日志文件可归档。")
            return
        self.logger.ok(f"日志已归档：{path}")
        messagebox.showinfo("归档完成", f"日志已打包为：\n{path}")

    def _set_running(self, running: bool) -> None:
        self.btn_start.configure(state="disabled" if running else "normal",
                                 text="采集中…" if running else "▶  开始采集")
        self.btn_stop.configure(state="normal" if running else "disabled")
        self.btn_rebuild.configure(state="disabled" if running else "normal")
        if running:
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.configure(value=0)

    # ================================================================ 日志
    def _poll_log(self) -> None:
        try:
            for _ in range(200):
                line = self.logger.log_queue.get_nowait()
                self._append_log(line)
        except queue.Empty:
            pass
        # 后台线程投递的界面回调在这里统一执行：Tk 只能在主线程碰，
        # 之前从工作线程直接调 after() 会偶发「main thread is not in main loop」。
        try:
            for _ in range(200):
                func, args, kwargs = self._ui_queue.get_nowait()
                try:
                    func(*args, **kwargs)
                except Exception:
                    pass
        except queue.Empty:
            pass
        self.after(180, self._poll_log)

    def _append_log(self, line: str) -> None:
        tag = "INFO"
        if "[ERROR]" in line or "Traceback" in line:
            tag = "ERROR"
        elif "[WARNING]" in line:
            tag = "WARN"
        elif "[成功]" in line:
            tag = "OK"
        try:
            time_part, _, rest = line.partition(" ")
            self.log_text.configure(state="normal")
            self.log_text.insert("end", time_part + " ", "TIME")
            self.log_text.insert("end", rest + "\n", tag)
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        except Exception:
            pass

    # ================================================================ 通用
    def _ui(self, func, *args, **kwargs) -> None:
        """从后台线程回到主线程执行界面操作。

        只把「要做什么」放进队列，由主线程的轮询统一执行；
        不在工作线程里直接调用任何 Tk 方法（那是未定义行为）。
        """
        self._ui_queue.put((func, args, kwargs))

    def _info(self, title: str, message: str) -> None:
        messagebox.showinfo(title, message)

    def _warn(self, title: str, message: str) -> None:
        messagebox.showwarning(title, message)

    def _on_close(self) -> None:
        try:
            sched = getattr(self, "scheduler", None)
            if sched is not None:
                sched.stop()
            if self.worker and self.worker.is_alive():
                if not messagebox.askyesno("任务进行中", "采集任务仍在运行，确定退出吗？"):
                    if sched is not None:
                        sched.start()          # 被取消退出，把定时器还回去
                    return
                self.stop_event.set()
            self._save_config_from_ui()
            self.logger.close()
        except Exception:
            pass
        self.destroy()
