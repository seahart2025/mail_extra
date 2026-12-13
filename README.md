# 厦门高士达自动邮件信息采集工具

把企业邮箱里的供应商回函（Excel）与发票（PDF）自动收取、按年月归档，合并成一张可筛选、可透视的汇总清单。全程只读：不标已读、不移动、不外发。

官网：<http://ai.excelyun.cn/mail_extra/>
下载：<https://github.com/seahart2025/mail_extra/releases/latest>

---

## 目录结构

| 目录 | 内容 | 说明 |
|---|---|---|
| `app/` | 桌面程序源码（Python + tkinter） | 入口 `app/main.py`，七页签界面，详见 [app/README.md](app/README.md) |
| `web/` | 官网源文件（经典 ASP + 静态页） | 部署到 `ai.excelyun.cn/mail_extra/`，详见 [web/README.md](web/README.md) |
| `.github/workflows/build.yml` | 双平台构建 | Windows x64 与 macOS arm64 各跑各的 runner，打 tag 自动发 Release |

本地工作区还有三个不入库的目录：

- `release/` —— 打包成品（exe、zip、使用说明）
- `docs/` —— 方案文档
- `app/data/`、`app/logs/`、`app/attach/`、`app/out/` —— 运行时数据（含真实邮件与企业邮箱凭据）

## 打包

在 `app/` 目录下执行：

```bash
pip install pyinstaller openpyxl xlrd pyodbc
pyinstaller --noconfirm --clean --onefile --windowed --noupx \
  --name AutomatedMailCollector \
  --exclude-module pandas --exclude-module numpy \
  --exclude-module matplotlib --exclude-module PIL \
  main.py
```

产物在 `app/dist/AutomatedMailCollector.exe`，约 19 MB，双击即用，不需要装 Python。

## 关于凭据

本仓库**不含**任何邮箱口令、数据库口令或真实业务数据：

- `app/data/`（`config.json` 含企业邮箱账号与混淆后的口令）、`app/logs/`、`app/attach/`、`app/out/` 全部在 `.gitignore` 中排除；
- 网站数据库连接只提交模板 `web/db.sample.asp`（占位符），真实的 `web/db.asp` 留在本机；
- 发给用户的安装包里只有一个 exe 和一份说明，不带任何配置。

口令在本地以「固定密钥 XOR + Base64」混淆保存（`password_enc`），这只防肉眼误读、不防拿到文件的人，因此 `app/data/config.json` 与「导出配置」得到的文件都应视同密码本身，不要外发。
