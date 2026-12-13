<%
' ============================================================
'  db.sample.asp —— 数据库连接模板
'
'  用法：复制本文件为 db.asp，填入真实的服务器地址、库名与账号口令。
'  db.asp 已在 .gitignore 中排除，不会被提交到版本库。
'
'  SQL Server 侧还需确认：启用 TCP/IP 协议、放行 1433 端口、
'  该账号对 t_regist / t_feedback 两张表有读写权限。
' ============================================================
Dim DB_SERVER, DB_NAME, DB_USER, DB_PASS
DB_SERVER = "127.0.0.1"          ' 服务器地址，如 192.168.1.10 或 localhost
DB_NAME   = "your_database"      ' 数据库名
DB_USER   = "your_user"          ' 登录账号
DB_PASS   = "your_password"      ' 登录口令

' 打开连接；失败时输出独立错误页并终止，避免半截页面
Function OpenConn()
    Dim c, cs
    Set c = Server.CreateObject("ADODB.Connection")
    cs = "Provider=SQLOLEDB;Data Source=" & DB_SERVER & _
         ";Initial Catalog=" & DB_NAME & _
         ";User ID=" & DB_USER & ";Password=" & DB_PASS & ";"
    Err.Clear
    On Error Resume Next
    c.Open cs
    If Err.Number <> 0 Then
        Dim msg
        msg = Server.HTMLEncode(Err.Description)
        Response.Buffer = True
        Response.Clear
        Response.Write "<!DOCTYPE html><html lang=""zh-CN""><head><meta charset=""UTF-8"">" & _
            "<title>数据库连接失败</title><style>" & _
            "body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;" & _
            "background:linear-gradient(180deg,#F8FCFF,#E4F1FF);color:#0B2447;" & _
            "font-family:'PingFang SC','Microsoft YaHei',sans-serif;padding:24px}" & _
            ".box{max-width:560px;background:rgba(255,255,255,.86);border:1px solid rgba(10,132,255,.18);" & _
            "border-radius:16px;padding:30px 28px;box-shadow:0 20px 48px rgba(10,132,255,.14)}" & _
            "h1{margin:0 0 10px;font-size:19px;color:#B4232A}" & _
            "p{margin:0 0 12px;font-size:14px;line-height:1.8;color:#3A5675}" & _
            "code{background:rgba(10,132,255,.09);padding:2px 6px;border-radius:5px;color:#0068D6}" & _
            "</style></head><body><div class=""box""><h1>数据库连接失败</h1>" & _
            "<p>错误原文：<code>" & msg & "</code></p>" & _
            "<p>请检查 <code>db.asp</code> 中的服务器地址、库名、账号与口令；" & _
            "并确认 SQL Server 已启用 TCP/IP、防火墙放行 1433 端口。</p>" & _
            "</div></body></html>"
        Response.End
    End If
    On Error GoTo 0
    Set OpenConn = c
End Function

' 取表单值：去 NUL、去首尾空白、限长
Function FormVal(key, maxLen)
    Dim v
    v = Replace(Request.Form(key) & "", Chr(0), "")
    v = Trim(v)
    If Len(v) > maxLen Then v = Left(v, maxLen)
    FormVal = v
End Function

' 取查询串值
Function QueryVal(key, maxLen)
    Dim v
    v = Replace(Request.QueryString(key) & "", Chr(0), "")
    v = Trim(v)
    If Len(v) > maxLen Then v = Left(v, maxLen)
    QueryVal = v
End Function

' HTML 输出转义
Function H(v)
    H = Server.HTMLEncode(v & "")
End Function

' 简易三元：IIfStr(条件, 真值, 假值)
Function IIfStr(cond, a, b)
    If cond Then IIfStr = a Else IIfStr = b
End Function

' 是否已注册（本会话内有效）
Function IsRegistered()
    IsRegistered = (Session("reg_ok") = True)
End Function

' 当前姓名（未注册时返回空）
Function RegName()
    RegName = Session("reg_name") & ""
End Function
%>
