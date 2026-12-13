<%
' ============================================================
'  inc_head.asp —— 公共页头（顶部条 + 概念核 banner）
'  调用页需先定义：PAGE_TITLE / PAGE_LEDE / PAGE_ACTIVE
'  PAGE_ACTIVE 取值： "" | "regst" | "problem" | "download"
' ============================================================
If IsEmpty(PAGE_TITLE) Then PAGE_TITLE = "厦门高士达自动邮件信息采集工具"
If IsEmpty(PAGE_LEDE)  Then PAGE_LEDE  = "邮件附件与发票自动采集 · 归档 · 汇总"
If IsEmpty(PAGE_ACTIVE) Then PAGE_ACTIVE = ""

' 当前页规范地址：拼上站点域名，供 canonical 与 og:url 使用
Dim CANONICAL_URL, OG_TYPE
CANONICAL_URL = "https://ai.excelyun.cn" & Request.ServerVariables("URL")
OG_TYPE = "website"
%><!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title><%=H(PAGE_TITLE)%> · 厦门高士达自动邮件信息采集工具</title>
<meta name="description" content="<%=H(PAGE_TITLE)%>：<%=H(PAGE_LEDE)%>。厦门高士达自动邮件信息采集工具，自动收下邮箱里的附件——表格合并成一张大表并可写入 SQL Server，图片与 PDF 发票原样下载归档，全程只读，邮件不标已读、不移动、不外发。">
<meta name="keywords" content="自动邮件信息采集,邮件附件采集工具,邮件附件自动下载,Excel附件合并成一张表,发票自动归档,SQL Server自动入库,厦门高士达">
<meta name="author" content="刘凌峰 · 厦门高士达技术咨询有限公司">
<meta name="robots" content="index,follow,max-image-preview:large">
<meta name="theme-color" content="#0A84FF">
<link rel="canonical" href="<%=CANONICAL_URL%>">
<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%27%20viewBox%3D%270%200%2064%2064%27%3E%3Crect%20width%3D%2764%27%20height%3D%2764%27%20rx%3D%2714%27%20fill%3D%27%230A84FF%27%2F%3E%3Cpath%20d%3D%27M14%2022h36v22H14z%27%20fill%3D%27none%27%20stroke%3D%27%23fff%27%20stroke-width%3D%273.4%27%20stroke-linejoin%3D%27round%27%2F%3E%3Cpath%20d%3D%27M14%2024l18%2013%2018-13%27%20fill%3D%27none%27%20stroke%3D%27%2300E5FF%27%20stroke-width%3D%273.4%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%2F%3E%3C%2Fsvg%3E">
<meta property="og:type" content="<%=OG_TYPE%>">
<meta property="og:site_name" content="厦门高士达">
<meta property="og:locale" content="zh_CN">
<meta property="og:title" content="<%=H(PAGE_TITLE)%>">
<meta property="og:description" content="<%=H(PAGE_LEDE)%>">
<meta property="og:url" content="<%=CANONICAL_URL%>">
<meta property="og:image" content="https://ai.excelyun.cn/mail_extra/assets/ui-mail.png">
<meta name="twitter:card" content="summary_large_image">
<link rel="stylesheet" href="assets/app.css">
</head>
<body>

<!-- ================= 顶部条 ================= -->
<div class="topbar">
  <div class="topbar-in">
    <a class="brand" href="index.html">
      <span class="brand-mark">
        <svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
          <path d="M4 6h16v12H4z"/><path d="m4 7 8 6 8-6"/>
        </svg>
      </span>
      <span class="brand-txt">
        <b>Automated Mail Collector</b>
        <small>厦门高士达邮件信息采集工具</small>
      </span>
    </a>
    <div class="top-links">
      <a href="index.html">产品介绍</a>
      <a href="regst.asp"<%=IIfStr(PAGE_ACTIVE="regst"," class=""on""","")%>>用户注册</a>
      <a href="problem.asp"<%=IIfStr(PAGE_ACTIVE="problem"," class=""on""","")%>>问题反馈</a>
      <a href="download.asp"<%=IIfStr(PAGE_ACTIVE="download"," class=""on""","")%>>下载</a>
    </div>
  </div>
</div>

<!-- ================= banner（含概念核） ================= -->
<header class="banner">
  <div class="banner-core" aria-hidden="true">
    <span class="ring"></span><span class="ring"></span><span class="ring"></span>
    <span class="ray" style="transform:rotate(18deg)"></span>
    <span class="ray" style="transform:rotate(78deg)"></span>
    <span class="ray" style="transform:rotate(138deg)"></span>
    <span class="ray" style="transform:rotate(198deg)"></span>
    <span class="ray" style="transform:rotate(258deg)"></span>
    <span class="ray" style="transform:rotate(318deg)"></span>
    <span class="core"></span>
  </div>
  <div class="wrap banner-in">
    <span class="eyebrow"><span class="dot"></span>厦门高士达技术咨询有限公司</span>
    <h1><%=H(PAGE_TITLE)%></h1>
    <div class="en">Automated Mail Collector</div>
    <p class="lede"><%=PAGE_LEDE%></p>
  </div>
</header>

<main class="main">
  <div class="wrap">
