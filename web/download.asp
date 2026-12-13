<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<!--#include file="db.asp"-->
<%
Session.CodePage = 65001
Response.CodePage = 65001
Response.Charset  = "utf-8"
Response.Buffer   = True

' ------------------------------------------------------------
'  download.asp —— 下载中心 + 受控下发
'  ?f=mailtosheet  → 校验会话后下发安装包
'  无参数          → 显示下载中心页面
'  说明：zip 放在 /download/ 目录，该目录已在 web.config 的
'        hiddenSegments 中屏蔽，只能由本页从服务器端读取下发。
' ------------------------------------------------------------
Dim f, targetPath, targetName, targetLabel, fileMissing
f = LCase(QueryVal("f", 40))
targetPath = ""
targetName = ""
targetLabel = ""
fileMissing = False

If f <> "" Then
    Select Case f
        Case "win", "windows", "mailtosheet"
            ' 单文件 exe 版：解压后双击即用，不需要装 Python
            targetName  = "AutomatedMailCollector_20261213_win64.zip"
            targetLabel = "Windows 版"
            targetPath  = Server.MapPath("download/" & targetName)
        Case "mac", "macos"
            targetName  = "AutomatedMailCollector_20261213_mac_arm64.zip"
            targetLabel = "macOS 版"
            targetPath  = Server.MapPath("download/" & targetName)
        Case Else
            Response.Redirect "download.asp"
    End Select

    ' ---- 权限闸门：没有注册会话不许下
    If Not IsRegistered() Then
        Response.Redirect "regst.asp?need=1"
    End If

    Dim fso, st
    Set fso = Server.CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(targetPath) Then
        ' 备用位置：站点上一级的 _private 目录（IIS 默认禁用父路径，需容错）
        Dim altPath
        On Error Resume Next
        altPath = Server.MapPath("../_private/" & targetName)
        If Err.Number = 0 Then
            If fso.FileExists(altPath) Then targetPath = altPath
        End If
        Err.Clear
        On Error GoTo 0
    End If

    If Not fso.FileExists(targetPath) Then
        fileMissing = True
        Set fso = Nothing
    Else
        Set st = Server.CreateObject("ADODB.Stream")
        st.Type = 1
        st.Open
        st.LoadFromFile targetPath

        Response.Clear
        Response.ContentType = "application/octet-stream"
        Response.AddHeader "Content-Disposition", "attachment; filename=""" & targetName & """"
        Response.AddHeader "Content-Length", CStr(st.Size)
        Response.AddHeader "Cache-Control", "no-store"
        Response.BinaryWrite st.Read
        st.Close
        Set st = Nothing
        Set fso = Nothing
        Response.End
    End If
End If

' ------------------------------------------------------------
'  页面模式
' ------------------------------------------------------------
Dim PAGE_TITLE, PAGE_LEDE, PAGE_ACTIVE
PAGE_TITLE  = "下载中心"
PAGE_LEDE   = "免安装的<b>可执行文件版</b>，解压双击就能用，不需要装 Python。完成注册后即可下载；新版本也在这里更新。"
PAGE_ACTIVE = "download"

' 页面渲染前先探一眼服务器上到底有哪些包：有就显示下载按钮，
' 没有就标成「即将上传」。这样页面永远和实际文件一致，
' 以后 macOS 包一放上去，按钮自动亮起来，不用再改代码。
Dim fsoChk, WIN_PKG, MAC_PKG, winOK, macOK
WIN_PKG = "AutomatedMailCollector_20261213_win64.zip"
MAC_PKG = "AutomatedMailCollector_20261213_mac_arm64.zip"
winOK = False
macOK = False
Set fsoChk = Server.CreateObject("Scripting.FileSystemObject")
On Error Resume Next
winOK = fsoChk.FileExists(Server.MapPath("download/" & WIN_PKG))
macOK = fsoChk.FileExists(Server.MapPath("download/" & MAC_PKG))
Err.Clear
On Error GoTo 0
Set fsoChk = Nothing

Dim logged, who
logged = IsRegistered()
who    = RegName()
%>
<!--#include file="inc_head.asp"-->
      <div class="two-col">

        <section class="card">
          <div class="card-title"><i></i>安装包下载</div>
          <div class="card-sub">免安装的可执行文件版：解压后双击即用，<b>不需要装 Python</b>、不写注册表、不改系统设置；换电脑拷走整个文件夹即可迁移。</div>

<% If fileMissing Then %>
          <div class="alert err">
            <span class="ic">!</span>
            <div><b><%=H(targetLabel)%>安装包还没上传。</b>请把 <code><%=H(targetName)%></code> 放到本站 <code>download/</code> 目录后重试，或联系技术支持领取。</div>
          </div>
<% End If %>

<% If Not logged Then %>
          <div class="alert warn">
            <span class="ic">!</span>
            <div><b>下载需要先注册。</b>注册只填姓名、公司、联系方式，提交后立即获得下载权限，不设密码、不用登录。
              <a href="regst.asp" style="color:#8A5600;font-weight:700;border-bottom:1px dashed rgba(217,138,0,.6)">去注册 →</a></div>
          </div>
<% End If %>

          <div class="dl-box dl-row">
            <div class="dl-icon">
              <svg viewBox="0 0 24 24"><path d="M12 3v12"/><path d="m7 12 5 5 5-5"/><path d="M4 21h16"/></svg>
            </div>
            <div class="dl-info">
              <b>Automated Mail Collector<span class="ver">2026 年 12 月版</span></b>
              <span>Windows 10 / 11 · 64 位 · 压缩包内含 exe 与使用说明 · 约 18.7 MB</span>
            </div>
<% If logged Then %>
<% If winOK Then %>
            <a class="btn btn-primary" href="download.asp?f=win">下载 Windows 版</a>
<% Else %>
            <a class="btn btn-ghost" href="https://github.com/seahart2025/mail_extra/releases/latest" target="_blank" rel="noopener">从 GitHub 获取 ↗</a>
<% End If %>
<% End If %>
          </div>

          <div class="dl-box dl-row">
            <div class="dl-icon">
              <svg viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="12" rx="2"/><path d="M8 20h8"/><path d="M12 16v4"/></svg>
            </div>
            <div class="dl-info">
              <b>Automated Mail Collector<span class="ver">macOS</span></b>
              <span>macOS 12 以上 · Apple 芯片（M 系列）· 压缩包内为 .app · 约 11.7 MB · 不含 SQL Server 入库</span>
            </div>
<% If logged Then %>
<% If macOK Then %>
            <a class="btn btn-primary" href="download.asp?f=mac">下载 macOS 版</a>
<% Else %>
            <a class="btn btn-ghost" href="https://github.com/seahart2025/mail_extra/releases/latest" target="_blank" rel="noopener">从 GitHub 获取 ↗</a>
<% End If %>
<% End If %>
          </div>

          <div class="btn-row">
<% If logged Then %>
            <a class="btn btn-ghost" href="problem.asp">下载遇到问题</a>
            <a class="btn btn-ghost" href="index.html">先看看功能</a>
<% Else %>
            <a class="btn btn-primary" href="regst.asp">注册后下载</a>
            <a class="btn btn-ghost" href="index.html">先看看功能</a>
<% End If %>
          </div>

          <dl style="margin-top:26px">
            <div class="kv"><dt>文件内容</dt><dd>一个可执行文件 <code>AutomatedMailCollector.exe</code>，外加一份《使用说明.txt》</dd></div>
            <div class="kv"><dt>运行环境</dt><dd>Windows 10 / 11 64 位（macOS 版请选上面第二个）。<b>无需安装 Python</b></dd></div>
            <div class="kv"><dt>安装步骤</dt><dd>解压到任意文件夹 → 双击 <code>AutomatedMailCollector.exe</code>，首次启动约 3–8 秒</dd></div>
            <div class="kv"><dt>数据位置</dt><dd>首次运行在 exe 同级生成 data（配置与台账）、logs、attach、out，不上传云端</dd></div>
            <div class="kv"><dt>换机迁移</dt><dd>「使用说明」页可<b>导出配置</b>成一个文件，新电脑<b>导入</b>即恢复全部设置</dd></div>
          </dl>

          <div class="side-note" style="margin-top:20px">
            <b>为什么要注册才能下载？</b>发布新版本时，我们只给登记过的用户发更新提醒——省得你自己隔三差五回来盯官网有没有新版。
          </div>
        </section>

        <aside class="side">
          <div class="side-card">
            <h3>
              <svg viewBox="0 0 24 24"><path d="M4 6h16v12H4z"/><path d="m4 7 8 6 8-6"/></svg>
              下载后三步能跑起来
            </h3>
            <ul>
              <li>解压到一个你自己找得到的位置，如 <code>D:\工具\邮件采集</code></li>
              <li>双击 <code>AutomatedMailCollector.exe</code>，首次启动要自解压，稍慢属正常</li>
              <li>填邮箱服务器、账号、口令，点「测试连接」</li>
            </ul>
          </div>

          <div class="side-card">
            <h3>
              <svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>
              怎么知道有新版本
            </h3>
            <p>程序里点右上角「检查更新」即可。它会读官网的版本清单，直接告诉你：有新版本、已是最新，或者暂时连不上——不会含糊地说「应该是最新」。</p>
          </div>

<% If logged Then %>
          <div class="side-note">
            当前身份：<b><%=H(who)%></b>。本会话内可直接下载，关掉浏览器后需重新登记。
          </div>
<% End If %>
        </aside>
      </div>

      <div class="gh-band">
        <div class="gh-txt">
          <div class="gh-ic">
            <svg viewBox="0 0 24 24"><path d="M12 2a10 10 0 0 0-3.16 19.49c.5.09.68-.22.68-.48v-1.7c-2.78.6-3.37-1.34-3.37-1.34-.45-1.16-1.11-1.47-1.11-1.47-.91-.62.07-.61.07-.61 1 .07 1.53 1.03 1.53 1.03.89 1.53 2.34 1.09 2.91.83.09-.65.35-1.09.63-1.34-2.22-.25-4.56-1.11-4.56-4.94 0-1.09.39-1.98 1.03-2.68-.1-.25-.45-1.27.1-2.65 0 0 .84-.27 2.75 1.02a9.6 9.6 0 0 1 5 0c1.91-1.29 2.75-1.02 2.75-1.02.55 1.38.2 2.4.1 2.65.64.7 1.03 1.59 1.03 2.68 0 3.84-2.34 4.69-4.57 4.94.36.31.68.92.68 1.85v2.74c0 .27.18.58.69.48A10 10 0 0 0 12 2z"/></svg>
          </div>
          <div>
            <b>不想注册？也可以直接从 GitHub 下载</b>
            <span>安装包挂在 Releases，点开即取，Windows 与 macOS 两版都在；源码与提交记录一并公开，你可以先审阅再决定要不要装。</span>
          </div>
        </div>
        <div class="btn-row" style="margin:0">
          <a class="btn btn-primary" href="https://github.com/seahart2025/mail_extra/releases/latest" target="_blank" rel="noopener">最新版 Releases ↗</a>
          <a class="btn btn-ghost" href="https://github.com/seahart2025/mail_extra" target="_blank" rel="noopener">开源项目主页 ↗</a>
        </div>
      </div>
<!--#include file="inc_foot.asp"-->
