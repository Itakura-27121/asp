<!-- command.asp Rev 11.6.10 -->
<%
'************************************************************************
'*  ファイル名      : command.asp
'*  機能概要        : コマンド画面表示
'*  備考            :
'*  更新履歴        : 2011/06/10 Rev 11.6.10 新規作成 by 橋本
'************************************************************************

'画面表示カウントを取得
Dim xDispCount
Dim xCookieCount
Call cfMoveCount(xCookieCount,xDispCount)

%>
<div class="divImageBox">
  <%' 左側 %>
  <img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" alt="検索" class="img_left img_button" onclick="asjOnclickSearch()">
  <% '右側 %>
  <% Call csCommonCommandButton(P_CON_TITLE, apStrStartMode, SYS_PORTAL_ID_URIAGE) %>
  <img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" onclick="asjOnclickUpdate()">
  <% Call csBackCommandButton("frmSearch",xDispCount) %>
</div>
