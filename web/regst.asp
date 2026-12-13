<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<!--#include file="db.asp"-->
<%
Session.CodePage = 65001
Response.CodePage = 65001
Response.Charset  = "utf-8"

Dim PAGE_TITLE, PAGE_LEDE, PAGE_ACTIVE
PAGE_TITLE  = "用户注册"
PAGE_LEDE   = "填一次信息，换一个不用再手工另存的工具。<b>注册后可下载完整安装包</b>，并获得版本更新提醒与技术支持。"
PAGE_ACTIVE = "regst"

Dim needReg, already
needReg = (QueryVal("need", 10) = "1")
%>
<!--#include file="inc_head.asp"-->
<%
already = IsRegistered()
%>
      <div class="two-col">

        <!-- ============ 左：注册表单 ============ -->
        <section class="card">
          <div class="card-title"><i></i>填写注册信息</div>
          <div class="card-sub">带 <span style="color:#E5484D">*</span> 为必填。信息仅用于版本通知与技术支持，不做他用、不外传。</div>

<% If needReg Then %>
          <div class="alert warn">
            <span class="ic">!</span>
            <div><b>下载需要先完成注册。</b>填完这一页就能直接下载安装包，过程和填一张名片差不多。</div>
          </div>
<% End If %>

<% If already Then %>
          <div class="alert ok">
            <span class="ic">✓</span>
            <div>你已在本会话中完成注册（<%=H(RegName())%>），可直接前往
              <a href="download.asp" style="color:#0068D6;font-weight:700;border-bottom:1px dashed rgba(10,132,255,.5)">下载页</a>。
              重新提交会更新你的登记信息。</div>
          </div>
<% End If %>

          <form action="regst_save.asp" method="post" onsubmit="return checkReg();" autocomplete="off">
            <div class="grid2">
              <div class="fld">
                <label for="uname">姓名<span class="req">*</span></label>
                <input type="text" id="uname" name="uname" maxlength="40" placeholder="请输入您的姓名">
              </div>
              <div class="fld">
                <label for="company">公司名称<span class="req">*</span></label>
                <input type="text" id="company" name="company" maxlength="80" placeholder="请输入公司全称">
              </div>
            </div>

            <div class="grid2">
              <div class="fld">
                <label for="contact">联系方式<span class="req">*</span></label>
                <input type="text" id="contact" name="contact" maxlength="50" placeholder="手机号或邮箱">
                <div class="hint">下载凭证、版本更新提醒都通过它联系</div>
              </div>
              <div class="fld">
                <label for="source">获知途径<span class="req">*</span></label>
                <select id="source" name="source">
                  <option value="">请选择</option>
                  <option value="搜索引擎">搜索引擎</option>
                  <option value="朋友推荐">朋友推荐</option>
                  <option value="行业群/社群">行业群 / 社群</option>
                  <option value="社交媒体">社交媒体</option>
                  <option value="官网直接访问">官网直接访问</option>
                  <option value="其他">其他</option>
                </select>
              </div>
            </div>

            <label class="chk">
              <input type="checkbox" id="agree" name="agree" value="1">
              <span>我同意贵司通过上述联系方式，就<b>版本更新与技术支持</b>与我联系；我理解本工具只读取我配置的邮箱，数据保存在本机。</span>
            </label>

            <div class="btn-row">
              <button type="submit" class="btn btn-primary btn-block">
                <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3v12"/><path d="m7 12 5 5 5-5"/><path d="M4 21h16"/></svg>
                提交注册并前往下载
              </button>
            </div>
            <div class="hint" style="margin-top:10px;font-size:11.8px;color:#6B87A6">
              提交后立即获得下载权限，本会话内无需重复注册。
            </div>
          </form>
        </section>

        <!-- ============ 右：说明 ============ -->
        <aside class="side">
          <div class="side-card">
            <h3>
              <svg viewBox="0 0 24 24"><path d="M12 3 4 6v6c0 5 8 9 8 9s8-4 8-9V6z"/><path d="m9 12 2 2 4-4"/></svg>
              注册后你能拿到
            </h3>
            <ul>
              <li>完整安装包（含全部源码与说明）</li>
              <li>后续版本更新提醒，不用自己盯官网</li>
              <li>配置与使用问题的一对一答疑</li>
              <li>Excel 模板适配的免费指导</li>
            </ul>
          </div>

          <div class="side-card">
            <h3>
              <svg viewBox="0 0 24 24"><rect x="4" y="10" width="16" height="10" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3"/></svg>
              我们怎么处理你的信息
            </h3>
            <p>姓名、公司、联系方式只存在贵司自己的数据库里，用于版本通知与技术支持；不卖给第三方，不做营销群发。程序本身不上传任何邮件内容——所有数据只在你自己的电脑与邮箱之间流转。</p>
          </div>

          <div class="side-note">
            已有同事注册过？同一个联系方式重复提交不会产生重复记录，直接覆盖更新即可。
          </div>
        </aside>
      </div>

<script>
function checkReg() {
  var uname   = document.getElementById("uname").value.trim();
  var company = document.getElementById("company").value.trim();
  var contact = document.getElementById("contact").value.trim();
  var source  = document.getElementById("source").value;
  var agree   = document.getElementById("agree").checked;

  if (!uname || !company || !contact || !source) {
    alert("请把带 * 的必填项填完整。");
    return false;
  }
  if (contact.length < 5) {
    alert("联系方式看着不太对，请填手机号或邮箱。");
    return false;
  }
  if (!agree) {
    alert("请先勾选同意，我们才能就版本更新与技术支持联系你。");
    return false;
  }
  return true;
}
</script>
<!--#include file="inc_foot.asp"-->
