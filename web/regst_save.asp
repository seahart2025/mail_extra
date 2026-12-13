<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<!--#include file="db.asp"-->
<%
Session.CodePage = 65001
Response.CodePage = 65001
Response.Charset  = "utf-8"

' ------------------------------------------------------------
'  注册处理：校验 → 查重 → 落库 → 建立下载会话
' ------------------------------------------------------------
Dim PAGE_TITLE, PAGE_LEDE, PAGE_ACTIVE
PAGE_TITLE  = "注册结果"
PAGE_LEDE   = "登记完成即可下载；同一个联系方式重复提交不会产生重复记录。"
PAGE_ACTIVE = "regst"

Dim uname, company, contact, source, agree
uname   = FormVal("uname", 40)
company = FormVal("company", 400)
contact = FormVal("contact", 50)
source  = FormVal("source", 40)
agree   = FormVal("agree", 4)

Dim errMsg, okFlag, isOld, toolsName
errMsg  = ""
okFlag  = False
isOld   = False
' tools 列是 nvarchar(50)，这里统一填默认值「邮件采集工具」
toolsName = "邮件采集工具"

If uname = "" Or company = "" Or contact = "" Or source = "" Then
    errMsg = "必填项没有填完（姓名、公司、联系方式、获知途径）。"
ElseIf Len(contact) < 5 Then
    errMsg = "联系方式看起来不完整，请填手机号或邮箱。"
ElseIf agree <> "1" Then
    errMsg = "需要勾选同意，我们才能就版本更新与技术支持与你联系。"
End If

If errMsg = "" Then
    Dim conn, cmd, rs, affected
    Set conn = OpenConn()

    ' --- 查重：同一联系方式视为同一人，不重复插入
    On Error Resume Next
    Set cmd = Server.CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = conn
    cmd.CommandType = 1
    cmd.CommandText = "SELECT TOP 1 uname FROM t_regist WHERE contact = ?"
    cmd.Parameters.Append cmd.CreateParameter("c1", 202, 1, 50, contact)
    Set rs = cmd.Execute()
    If Err.Number <> 0 Then
        errMsg = "查询登记表失败：" & Err.Description
        Err.Clear
    ElseIf Not rs.EOF Then
        isOld = True
    End If
    rs.Close
    Set rs = Nothing
    Set cmd = Nothing
    On Error GoTo 0

    If errMsg = "" Then
        On Error Resume Next
        Dim conn2, cmd2
        Set cmd2 = Server.CreateObject("ADODB.Command")
        Set cmd2.ActiveConnection = conn
        cmd2.CommandType = 1

        If isOld Then
            ' 老用户：更新登记信息，不产生第二条记录；顺手刷新登记时间
            cmd2.CommandText = "UPDATE t_regist SET uname = ?, company = ?, source = ?, tools = ?, " & _
                               "reg_time = GETDATE() WHERE contact = ?"
            cmd2.Parameters.Append cmd2.CreateParameter("u",  202, 1, 50,  uname)
            cmd2.Parameters.Append cmd2.CreateParameter("co", 202, 1, 500, company)
            cmd2.Parameters.Append cmd2.CreateParameter("s",  202, 1, 200, source)
            cmd2.Parameters.Append cmd2.CreateParameter("t",  202, 1, 50,  toolsName)
            cmd2.Parameters.Append cmd2.CreateParameter("ct", 202, 1, 50,  contact)
        Else
            ' 严格按 t_regist 的实际列：id / uname / company / contact /
            ' source / reg_time(datetime) / tools(nvarchar 50)
            cmd2.CommandText = "INSERT INTO t_regist (uname, company, contact, source, reg_time, tools) " & _
                               "VALUES (?, ?, ?, ?, GETDATE(), ?)"
            cmd2.Parameters.Append cmd2.CreateParameter("u",  202, 1, 50,  uname)
            cmd2.Parameters.Append cmd2.CreateParameter("co", 202, 1, 500, company)
            cmd2.Parameters.Append cmd2.CreateParameter("ct", 202, 1, 50,  contact)
            cmd2.Parameters.Append cmd2.CreateParameter("s",  202, 1, 200, source)
            cmd2.Parameters.Append cmd2.CreateParameter("t",  202, 1, 50,  toolsName)
        End If

        cmd2.Execute affected
        If Err.Number <> 0 Then
            errMsg = "写入登记表失败：" & Err.Description
            Err.Clear
        Else
            okFlag = True
        End If

        On Error GoTo 0
        If IsObject(cmd2) Then
            Set cmd2 = Nothing
        End If
    End If

    conn.Close
    Set conn = Nothing
End If

' --- 建立下载会话（Session 内有效，无需记密码）
If okFlag Then
    Session("reg_ok")      = True
    Session("reg_name")    = uname
    Session("reg_contact") = contact
    Session.Timeout        = 60
End If
%>
<!--#include file="inc_head.asp"-->
      <section class="card result">

<% If okFlag Then %>
        <div class="big ok">✓</div>
        <h2><% If isOld Then %>登记信息已更新<% Else %>注册成功<% End If %></h2>
        <p>下载权限已开通，下面这个包就是完整工具。</p>

        <div class="meta">
          <div><span>姓名</span><b><%=H(uname)%></b></div>
          <div><span>公司</span><b><%=H(company)%></b></div>
          <div><span>联系方式</span><b><%=H(contact)%></b></div>
          <div><span>登记状态</span><b><% If isOld Then %>已存在，本次为更新<% Else %>首次登记<% End If %></b></div>
        </div>

        <div class="dl-box" style="text-align:left">
          <div class="dl-icon">
            <svg viewBox="0 0 24 24"><path d="M12 3v12"/><path d="m7 12 5 5 5-5"/><path d="M4 21h16"/></svg>
          </div>
          <div class="dl-info">
            <b>Automated Mail Collector<span class="ver">2026 年 12 月版</span></b>
            <span>Windows 免安装 exe 版 · 约 18.7 MB · 解压双击即用，无需安装 Python</span>
          </div>
        </div>

        <div class="btn-row" style="justify-content:center">
          <a class="btn btn-primary" href="download.asp?f=win" id="dlBtn">立即下载</a>
          <a class="btn btn-ghost" href="download.asp">macOS 版 / 下载中心</a>
        </div>
        <p style="margin-top:16px;font-size:12px;color:#6B87A6">3 秒后将自动开始下载……</p>
        <script>
          setTimeout(function () {
            var b = document.getElementById('dlBtn');
            if (b) { window.location.href = b.getAttribute('href'); }
          }, 3000);
        </script>

<% Else %>
        <div class="big err">!</div>
        <h2>没有登记成功</h2>
        <p><%=H(errMsg)%></p>
        <div class="btn-row" style="justify-content:center">
          <a class="btn btn-primary" href="regst.asp">返回修改</a>
          <a class="btn btn-ghost" href="problem.asp">遇到了问题？告诉我们</a>
        </div>
<% End If %>

      </section>
<!--#include file="inc_foot.asp"-->
