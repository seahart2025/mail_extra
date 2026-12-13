<!--#include file="db.asp"-->
<%
' ============================================================
'  inc_head.asp —— 公共页头（顶部条 + 概念核 banner）
'  调用页需先定义：PAGE_TITLE / PAGE_LEDE / PAGE_ACTIVE
'  PAGE_ACTIVE 取值： "" | "regst" | "problem" | "download"
' ============================================================
If IsEmpty(PAGE_TITLE) Then PAGE_TITLE = "厦门高士达自动邮件信息采集工具"
If IsEmpty(PAGE_LEDE)  Then PAGE_LEDE  = "邮件附件与发票自动采集 · 归档 · 汇总"
If IsEmpty(PAGE_ACTIVE) Then PAGE_ACTIVE = ""
%><!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title><%=H(PAGE_TITLE)%> · MailToSheet Collector</title>
<meta name="description" content="厦门高士达自动邮件信息采集工具 MailToSheet Collector：自动收取供应商 Excel 回函与发票，按年月归档，合并成一张汇总清单。">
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
        <b>MailToSheet Collector</b>
        <small>厦门高士达 · 邮件信息采集</small>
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
    <span class="eyebrow"><span class="dot"></span>厦门高士达技术咨询有限公司 · 2026 年 12 月版</span>
    <h1><%=H(PAGE_TITLE)%></h1>
    <div class="en">MailToSheet Collector</div>
    <p class="lede"><%=PAGE_LEDE%></p>
  </div>
</header>

<main class="main">
  <div class="wrap">
