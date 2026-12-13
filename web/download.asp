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
Dim f, targetPath, targetName, fileMissing
f = LCase(QueryVal("f", 40))
targetPath = ""
targetName = ""
fileMissing = False

If f <> "" Then
    Select Case f
        Case "mailtosheet"
            targetName = "MailToSheet_20261213.zip"
            ' 优先站点内 download/ 目录；若该目录不可用，退回站点上一级的 _private/
            targetPath = Server.MapPath("download/" & targetName)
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
PAGE_LEDE   = "完整安装包在这里。<b>完成注册后即可下载</b>；同一个安装包，后续版本会在这里更新。"
PAGE_ACTIVE = "download"

Dim logged, who
logged = IsRegistered()
who    = RegName()
%>
<!--#include file="inc_head.asp"-->
      <div class="two-col">

        <section class="card">
          <div class="card-title"><i></i>安装包下载</div>
          <div class="card-sub">解压即用，不写注册表、不改系统设置；换电脑拷走整个文件夹即可迁移。</div>

<% If fileMissing Then %>
          <div class="alert err">
            <span class="ic">!</span>
            <div><b>安装包文件不在服务器上。</b>请把 <code>MailToSheet_20261213.zip</code> 放到本站 <code>download/</code> 目录后重试，或联系技术支持。</div>
          </div>
<% End If %>

<% If Not logged Then %>
          <div class="alert warn">
            <span class="ic">!</span>
            <div><b>下载需要先注册。</b>注册只填姓名、公司、联系方式，提交后立即获得下载权限，不设密码、不用登录。
              <a href="regst.asp" style="color:#8A5600;font-weight:700;border-bottom:1px dashed rgba(217,138,0,.6)">去注册 →</a></div>
          </div>
<% End If %>

          <div class="dl-box">
            <div class="dl-icon">
              <svg viewBox="0 0 24 24"><path d="M12 3v12"/><path d="m7 12 5 5 5-5"/><path d="M4 21h16"/></svg>
            </div>
            <div class="dl-info">
              <b>Automated Mail Collector<span class="ver">2026 年 12 月版</span></b>
              <span>Windows · ZIP 压缩包 · 约 93 KB · build 20261213</span>
            </div>
          </div>

          <div class="btn-row">
<% If logged Then %>
            <a class="btn btn-primary" href="download.asp?f=mailtosheet">
              <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3v12"/><path d="m7 12 5 5 5-5"/><path d="M4 21h16"/></svg>
              下载安装包
            </a>
            <a class="btn btn-ghost" href="problem.asp">下载遇到问题</a>
<% Else %>
            <a class="btn btn-primary" href="regst.asp">注册后下载</a>
            <a class="btn btn-ghost" href="index.html">先看看功能</a>
<% End If %>
          </div>

          <dl style="margin-top:26px">
            <div class="kv"><dt>文件内容</dt><dd>全部程序源码、依赖清单、README 说明、一键启动脚本</dd></div>
            <div class="kv"><dt>运行环境</dt><dd>Windows 10 / 11，需本机已安装 Python 3.10 以上</dd></div>
            <div class="kv"><dt>安装步骤</dt><dd>解压 → 双击 <code>启动.bat</code>（或 <code>python main.py</code>）</dd></div>
            <div class="kv"><dt>数据位置</dt><dd>配置、台账、归档附件全部生成在程序目录内，不上传云端</dd></div>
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
              <li>解压到一个<b>路径不带中文</b>的目录（如 D:\Tools\MailToSheet）</li>
              <li>双击「启动.bat」，首次会提示装依赖</li>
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
<!--#include file="inc_foot.asp"-->
