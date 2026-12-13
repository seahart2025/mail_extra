# Web 目录说明（部署与版本更新）

这是 MailToSheet Collector 的整套网页：介绍站、用户注册、问题反馈、受控下载，以及版本清单。
技术栈与贵司现有站点一致：**经典 ASP（VBScript）+ SQL Server**，纯静态样式，无外部 CDN 依赖。

计划访问地址：`https://ai.excelyun.cn/mail_Extra/`

---

## 一、目录结构

```
Web/
├─ index.html                 介绍站（单页，蓝色科技版）
├─ regst.asp                  用户注册
├─ regst_save.asp             注册处理（查重 → 落库 → 开下载权限）
├─ problem.asp                问题反馈
├─ feedback_save.asp          反馈处理（写入 t_feedback）
├─ download.asp               下载中心 + 受控文件下发
├─ db.asp                     数据库连接与公用函数（改库只改这里，不入版本库）
├─ db.sample.asp              上面那个文件的模板，部署时复制改名
├─ inc_head.asp               公共页头（顶部条 + 概念核 banner）
├─ inc_foot.asp               公共页脚
├─ web.config                 默认文档 + 屏蔽 download 目录
├─ db_setup.sql               建表脚本（t_regist / t_feedback）
├─ _diag.asp                  ★ 数据库自检页（仅内网可访问，排障完请删除）
├─ update/
│   └─ mail_collector.json    ★ 版本清单，程序「检查更新」读它
├─ download/
│   └─ MailToSheet_20261213.zip   安装包（不可直接 URL 访问）
└─ assets/
    ├─ app.css                注册/反馈/下载页共用样式
    └─ ui-*.png               界面截图（介绍站用）
```

---

## 二、部署（IIS）

> **⚠ 一个必须先决定的事：版本清单放哪**
>
> 程序里的 `UPDATE_URL` 写的是 `https://ai.excelyun.cn/update/mail_collector.json`
> （站点**根**下的 update 目录），而介绍站与注册页部署在 `/mail_Extra/`。
> 两者不是同一个位置，必须二选一：
>
> - **方案 1（推荐，不用改程序）**：把 `Web/update/` 整个目录复制到**站点根**，
>   即 `\update\mail_collector.json`，访问路径 `https://ai.excelyun.cn/update/mail_collector.json`。
>   其余文件放 `\mail_Extra\`。
> - **方案 2**：清单跟着网站走，放 `\mail_Extra\update\mail_collector.json`，
>   同时把 `config.py` 的 `UPDATE_URL` 改成
>   `https://ai.excelyun.cn/mail_Extra/update/mail_collector.json`，并重新打包发版。
>
> 选错的表现是：程序点「检查更新」永远提示“暂时查不到”。部署完请用浏览器直接打开清单地址验证。

1. 把 `Web` 里的**站点文件**复制到站点下的 `mail_Extra` 目录
   （即站点根 `\mail_Extra\`，访问路径成为 `/mail_Extra/`）。
2. 按上面选定的方案，把 `Web/update/` 放到站点根 `\update\`（方案 1）。
3. **确认 IIS 已启用「ASP」功能**（服务器管理器 → 添加角色和功能 → IIS → 应用程序开发 → ASP）。
4. 执行 `db_setup.sql`（**已存在的表只补索引，不会改结构**）。
   两张表的字段必须与程序严格一致，缺任何一列都会报「列名 'xxx' 无效」：

   | 表 | 必需列 |
   |---|---|
   | `t_regist` | `id`、`uname`、`company`、`contact`、`source`、`reg_time`、`tools` |
   | `t_feedback` | `id`、`uname`、`contact`、`problem_type`、`problem_desc`、`feedback_time`、`tools` |

   `id` 必须是自增（IDENTITY），程序不显式写入它。
   `tools` 列长度 `nvarchar(50)`，程序固定写「邮件采集工具」。
   **表里多出来的列不会报错**，程序只写上面这些。
5. **把 `db.sample.asp` 复制一份改名 `db.asp`**，填入真实的 `DB_SERVER / DB_NAME / DB_USER / DB_PASS`。
   仓库里故意不含 `db.asp`，它写在 `.gitignore` 中，真实口令不会进版本库。
6. 把安装包放进 `download/` 目录（当前已放 `MailToSheet_20261213.zip`）。
7. 浏览器访问 `/mail_Extra/regst.asp`，填一条测试数据，确认能写入 `t_regist` 并跳下载。

> `download` 目录已在 `web.config` 的 `hiddenSegments` 中屏蔽，
> 直接访问 `/mail_Extra/download/MailToSheet_20261213.zip` 会 404；
> 只有 `download.asp` 能在服务器端读取并下发，且必须先有注册会话。

### 若出现 500.19（配置节被锁定）

说明上级站点的 `web.config` 锁定了这些节。两种处理：

- **方案 A**：删掉 `Web/web.config` 里的 `<security>` 整段，改为在 IIS 管理器里
  对该目录设置「请求筛选 → 隐藏段 → 添加 download」。
- **方案 B**：把 zip 移出站点目录（例如 `D:\_private\MailToSheet_20261213.zip`），
  `download.asp` 会自动在 `../_private/` 找（需在 IIS 里允许父路径，或直接改成绝对路径）。

无论哪种，**都不要**把 zip 放在能被 URL 直接命中的位置——那样注册就白做了。

---

## 三、只有注册用户能下载：它是怎么做到的

三道闸，缺一不可：

| 环节 | 做法 |
|---|---|
| 注册 | `regst_save.asp` 写库成功后设 `Session("reg_ok") = True`，有效期 60 分钟 |
| 校验 | `download.asp` 在流文件前判断会话；没有就 302 回 `regst.asp?need=1` 并提示原因 |
| 文件 | zip 在 `download/` 隐藏段里，URL 不可直达；文件名用白名单映射，不接受任意路径 |

补充说明：

- **不设密码**：登记信息本来就是名片级信息，再让客户记一套账号密码，流失率比防住的“盗链”损失更大。
- **按联系方式查重**：同一手机号/邮箱重复提交只做更新，不会在 `t_regist` 里堆重复行。
- **会话过期**：关掉浏览器或 60 分钟不操作，需重新登记（同一联系方式再填一次即可，不会产生新记录）。

> 如果以后要更严格的“账号 + 密码 + 找回”，再在 `t_regist` 上加 `pwd_hash`、`salt` 两列，
> 并新增 `login.asp`；现在的结构不阻碍升级。

---

## 四、版本更新：以后怎么让用户检测到新版本

这是整套机制的关键，**只有改这一个文件**，不用重发程序、不用通知每个人。

### 发版五步

1. **打包**：把新版本打成 zip，命名如 `MailToSheet_20270110.zip`，放进 `Web/download/`。
   （同时把 `download.asp` 白名单里加一条；或者沿用固定文件名 `MailToSheet_20261213.zip` 直接覆盖——
   后者更省事，但历史版本就留不住了，建议按日期命名。）
2. **改清单**：编辑 `Web/update/mail_collector.json`：

   ```json
   {
     "version": "2027年1月版",
     "build": 20270110,
     "date": "2027-01-10",
     "url": "https://ai.excelyun.cn/mail_Extra/download.asp",
     "notes": "1. 支持多邮箱合并；2. 修复发票重名"
   }
   ```

3. **上传**：把清单覆盖到 `https://ai.excelyun.cn/update/mail_collector.json`。
4. **改程序里的号**：新版本的 `config.py` 里把 `APP_VERSION` 与 `APP_BUILD` 一起改大
   （`APP_BUILD` 是纯数字，程序就是比它的大小）。
5. **自测**：旧版程序点「检查更新」，应提示“发现新版本”。

### 判定规则（写死在 `update_checker.py`）

- 只比 `build` 数字大小：`远端 > 本机` 才算有新版本，与日期、版本号文字无关；
- 清单没写 `build` 时退回比 `version` 文本，只要不同就提示去看一眼；
- **取不到就返回「暂时查不到」**，绝不冒充「已是最新」——这是刻意的，糊弄用户比报错更糟。

### 想先演练一次

把清单里的 `build` 临时改成 `99999999`，上传，用旧版程序点「检查更新」，
确认能弹出“发现新版本”；演练完把数字改回真实值。

### 缓存提醒

`mail_collector.json` **不要**设长缓存。程序请求时带了 `Cache-Control: no-cache`，
但如果前面挂了 CDN，仍建议对该路径设为「不缓存」或 1 分钟，否则用户可能读到旧清单。

---

## 五、常见问题

| 现象 | 原因 | 处理 |
|---|---|---|
| 访问 `.asp` 直接下载文件或 404 | IIS 未启用 ASP 功能 | 服务器管理器里勾上「ASP」 |
| 页面中文乱码 | 站点未按 UTF-8 输出 | 三个页面都设了 `CODEPAGE=65001`，另在 IIS 的「ASP → 代码页」里填 65001 |
| 500.19 配置错误 | 上级 web.config 锁定配置节 | 见第二节「方案 A / B」 |
| 注册提交后提示数据库连接失败 | `db.asp` 里的库地址/账号不对，或 SQL Server 未开 TCP/IP | 核对四项参数；用 SSMS 先连一次确认 |
| 提示“写入登记表失败：列名 'xxx' 无效” | 表里缺这一列，字段名与程序不一致 | 对照第二节第 4 步的字段清单，缺哪列补哪列 |
| 提示“查询登记表失败” | 连接通了但账号没有该表的 SELECT 权限 | 给 `trae` 账号授予 `db_datareader` + `db_datawriter` |
| 提示“将截断字符串或二进制数据” | 某列长度太短（常见 `tools` 不足 50） | 把该列放宽，或缩短写入内容 |
| 点下载跳回注册页 | 会话过期或换了浏览器 | 重新提交一次注册（不会产生重复记录） |
| 下载提示“安装包文件不在服务器上” | zip 没放进 `download/` | 放进去，或按方案 B 放到 `../_private/` |
| 检查更新一直“查不到” | 清单地址 404 / 非 HTTPS / 返回 HTML | 浏览器直接打开清单 URL，必须看到纯 JSON |
| 提交失败但看不出差在哪 | 错误被页面吞掉 | 打开 `/mail_Extra/_diag.asp`（仅内网），它会列出真实列、指出缺哪列，并试插一条再删掉 |

---

## 六、安全建议（上线前请过一眼）

1. **数据库口令不进版本库**：仓库里只有 `db.sample.asp`（占位符），真实的 `db.asp` 被 `.gitignore` 排除。
   部署时复制模板填入真实参数，并给该文件单独设 NTFS 权限（只允许 IIS 应用池账号读取）。
2. **全站上 HTTPS**：注册要提交联系方式，明文 HTTP 不合适。
3. **SQL 已全部参数化**：注册与反馈都用 `ADODB.Command` + 参数，不拼字符串，避免注入。
4. **输出已转义**：所有回显都过 `H()`（`Server.HTMLEncode`），防 XSS。
5. **反馈内容不做长度截断滥用**：`problem_desc` 上限 3000 字，库字段用 `NVARCHAR(MAX)`。
