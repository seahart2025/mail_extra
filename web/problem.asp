<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<!--#include file="db.asp"-->
<%
Session.CodePage = 65001
Response.CodePage = 65001
Response.Charset  = "utf-8"

Dim PAGE_TITLE, PAGE_LEDE, PAGE_ACTIVE
PAGE_TITLE  = "问题反馈"
PAGE_LEDE   = "卡住了、报错了、结果不对，都可以丢过来。<b>描述得越具体，定位越快</b>——最好带上截图和当天日志。"
PAGE_ACTIVE = "problem"

Dim preName, preContact
preName    = RegName()
preContact = Session("reg_contact") & ""
%>
<!--#include file="inc_head.asp"-->
      <div class="two-col">

        <section class="card">
          <div class="card-title"><i></i>描述你遇到的问题</div>
          <div class="card-sub">我们一般在工作时间内回复；紧急问题可直接加技术支持微信。</div>

          <form action="feedback_save.asp" method="post" onsubmit="return checkFb();" autocomplete="off">
            <div class="grid2">
              <div class="fld">
                <label for="uname">姓名<span class="req">*</span></label>
                <input type="text" id="uname" name="uname" maxlength="40"
                       value="<%=H(preName)%>" placeholder="怎么称呼你">
              </div>
              <div class="fld">
                <label for="contact">联系方式<span class="req">*</span></label>
                <input type="text" id="contact" name="contact" maxlength="50"
                       value="<%=H(preContact)%>" placeholder="手机号或邮箱，方便回你">
              </div>
            </div>

            <div class="grid2">
              <div class="fld">
                <label for="problem_type">问题类型<span class="req">*</span></label>
                <select id="problem_type" name="problem_type">
                  <option value="">请选择</option>
                  <option value="安装与启动">安装与启动</option>
                  <option value="连接邮箱失败">连接邮箱失败</option>
                  <option value="采集不到邮件或附件">采集不到邮件或附件</option>
                  <option value="Excel 解析结果不对">Excel 解析结果不对</option>
                  <option value="发票归档问题">发票归档问题</option>
                  <option value="定时执行没跑">定时执行没跑</option>
                  <option value="自动回复发送失败">自动回复发送失败</option>
                  <option value="检查更新异常">检查更新异常</option>
                  <option value="功能建议">功能建议</option>
                  <option value="其他">其他</option>
                </select>
              </div>
              <div class="fld">
                <label for="urgency">影响程度</label>
                <select id="urgency" name="urgency">
                  <option value="一般">一般：有点别扭，但还能用</option>
                  <option value="较急">较急：影响正常使用</option>
                  <option value="紧急">紧急：完全用不了 / 数据出错</option>
                </select>
              </div>
            </div>

            <div class="fld">
              <label for="version">使用的版本</label>
              <input type="text" id="version" name="version" maxlength="40"
                     value="2026年12月版" placeholder="如：2026年12月版（build 20261213）">
              <div class="hint">在程序「使用说明」页右上角能看到</div>
            </div>

            <div class="fld">
              <label for="problem_desc">问题描述<span class="req">*</span></label>
              <textarea id="problem_desc" name="problem_desc" maxlength="3000"
                        placeholder="建议按这四点写：&#10;1. 你做了什么操作（点了哪个按钮、填了什么）&#10;2. 期望的结果是什么&#10;3. 实际发生了什么（报错原文最好整段贴上来）&#10;4. 涉及哪封邮件 / 哪个附件（主题或文件名）"></textarea>
              <div class="hint warn">程序里的报错信息、logs 目录当天的日志、界面截图，这三样能省掉一半来回沟通。</div>
            </div>

            <div class="btn-row">
              <button type="submit" class="btn btn-primary btn-block">
                <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m3 3 18 18"/><path d="M10.5 5.5 12 4l9 8-2.5 2.2"/><path d="M3 12l4.5 4 2-1.8"/></svg>
                提交反馈
              </button>
            </div>
          </form>
        </section>

        <aside class="side">
          <div class="side-card">
            <h3>
              <svg viewBox="0 0 24 24"><path d="M4 6h16v12H4z"/><path d="m4 7 8 6 8-6"/></svg>
              想更快解决？附上这三样
            </h3>
            <ul>
              <li>报错原文（截图或整段复制）</li>
              <li><code>logs</code> 目录里当天的日志文件</li>
              <li>出问题那封邮件的主题，或附件文件名</li>
            </ul>
            <p style="margin-top:10px">有这三样，多数问题不用来回问就能定位。</p>
          </div>

          <div class="side-card">
            <h3>
              <svg viewBox="0 0 24 24"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg>
              也可以直接找人
            </h3>
            <p>技术支持微信：<b>18905920174</b><br>
               服务电话：<b>0592-2967000</b><br>
               邮箱：<b>seahart@163.com</b></p>
            <p style="margin-top:8px">加微信时说明一下是哪个工具的问题，通过更快。</p>
          </div>

          <div class="side-note">
            提交前先搜一眼「使用说明」页的常见问题，登录报错、解析为空、发票没进清单这几类，那里大多已有答案。
          </div>
        </aside>
      </div>

<script>
function checkFb() {
  var uname   = document.getElementById("uname").value.trim();
  var contact = document.getElementById("contact").value.trim();
  var type    = document.getElementById("problem_type").value;
  var desc    = document.getElementById("problem_desc").value.trim();

  if (!uname || !contact || !type) {
    alert("姓名、联系方式、问题类型都要填。");
    return false;
  }
  if (desc.length < 8) {
    alert("问题描述太短了，多写两句我们才好判断。");
    return false;
  }
  return true;
}
</script>
<!--#include file="inc_foot.asp"-->
