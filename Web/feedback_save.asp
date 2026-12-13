<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Session.CodePage = 65001
Response.CodePage = 65001
Response.Charset  = "utf-8"

' ------------------------------------------------------------
'  反馈处理：校验 → 写入 t_feedback → 结果页
' ------------------------------------------------------------
Dim PAGE_TITLE, PAGE_LEDE, PAGE_ACTIVE
PAGE_TITLE  = "反馈已提交"
PAGE_LEDE   = "收到你的反馈了。我们会按影响程度排队处理，紧急问题请直接加微信。"
PAGE_ACTIVE = "problem"

Dim uname, contact, ptype, pdesc, urgency, version
uname    = FormVal("uname", 40)
contact  = FormVal("contact", 80)
ptype    = FormVal("problem_type", 40)
pdesc    = FormVal("problem_desc", 3000)
urgency  = FormVal("urgency", 20)
version  = FormVal("version", 40)

If urgency = "" Then urgency = "一般"
If version = "" Then version = "未填写"

Dim errMsg, okFlag, ticket
errMsg = ""
okFlag = False
ticket = ""

If uname = "" Or contact = "" Or ptype = "" Then
    errMsg = "姓名、联系方式、问题类型都必须填写。"
ElseIf Len(contact) < 5 Then
    errMsg = "联系方式看起来不完整，请填手机号或邮箱。"
ElseIf Len(pdesc) < 8 Then
    errMsg = "问题描述太短，请再说清楚一点。"
End If

If errMsg = "" Then
    Dim conn, cmd
    Set conn = OpenConn()

    On Error Resume Next
    Set cmd = Server.CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = conn
    cmd.CommandType = 1
    cmd.CommandText = "INSERT INTO t_feedback (uname, contact, problem_type, problem_desc, urgency, version, tools, created_at) " & _
                      "VALUES (?, ?, ?, ?, ?, ?, ?, GETDATE())"
    cmd.Parameters.Append cmd.CreateParameter("u", 202, 1, 40, uname)
    cmd.Parameters.Append cmd.CreateParameter("ct", 202, 1, 80, contact)
    cmd.Parameters.Append cmd.CreateParameter("pt", 202, 1, 40, ptype)
    cmd.Parameters.Append cmd.CreateParameter("pd", 203, 1, 4000, pdesc)   ' adLongVarWChar
    cmd.Parameters.Append cmd.CreateParameter("ur", 202, 1, 20, urgency)
    cmd.Parameters.Append cmd.CreateParameter("v", 202, 1, 40, version)
    cmd.Parameters.Append cmd.CreateParameter("t", 202, 1, 120, "厦门高士达自动邮件信息采集工具 MailToSheet Collector")
    cmd.Execute

    If Err.Number <> 0 Then
        errMsg = "写入反馈表失败：" & Err.Description
        Err.Clear
    Else
        okFlag = True
        ' 给个可引用的编号：类型前两字 + 时间戳末六位
        ticket = "FB" & Right(CStr(Year(Now())), 2) & Right("0" & Month(Now()), 2) & _
                 Right("0" & Day(Now()), 2) & "-" & Right(CStr(Hour(Now()) * 100 + Minute(Now())), 4)
    End If
    On Error GoTo 0

    conn.Close
    Set conn = Nothing
End If
%>
<!--#include file="inc_head.asp"-->
      <section class="card result">

<% If okFlag Then %>
        <div class="big ok">✓</div>
        <h2>反馈已收到</h2>
        <p>我们会在工作时间内处理。如果是紧急问题，直接加微信 <b>18905920174</b> 更快。</p>

        <div class="meta">
          <div><span>反馈编号</span><b><%=H(ticket)%></b></div>
          <div><span>问题类型</span><b><%=H(ptype)%></b></div>
          <div><span>影响程度</span><b><%=H(urgency)%></b></div>
          <div><span>联系方式</span><b><%=H(contact)%></b></div>
        </div>

        <p style="font-size:12.6px;color:#6B87A6">下次来问进度时，报上面这个编号，我们查起来快。</p>

        <div class="btn-row" style="justify-content:center">
          <a class="btn btn-primary" href="index.html">返回首页</a>
          <a class="btn btn-ghost" href="problem.asp">再提一个问题</a>
        </div>

<% Else %>
        <div class="big err">!</div>
        <h2>没有提交成功</h2>
        <p><%=H(errMsg)%></p>
        <div class="btn-row" style="justify-content:center">
          <a class="btn btn-primary" href="problem.asp">返回修改</a>
          <a class="btn btn-ghost" href="index.html">返回首页</a>
        </div>
<% End If %>

      </section>
<!--#include file="inc_foot.asp"-->
