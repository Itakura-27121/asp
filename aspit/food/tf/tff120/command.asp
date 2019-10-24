<!-- command.asp Rev 12.12.19 -->
<%
'************************************************************************
'*	ファイル名        : command.asp
'*	機能概要          : コマンド画面表示
'*	備考              :
'*	更新履歴          : Rev 12.12.19 新規作成 by 井上
'************************************************************************
%>
<div class="divImageBox">
  <% '左側 %>
  <img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" alt="検索" class="img_left img_button">
  <% '右側 %>
  <% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"), SYS_PORTAL_ID_KOGUCHI) %>
  <img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button">
</div>
