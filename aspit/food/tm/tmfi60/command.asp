<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
	<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_SEARCH_AGAIN %>" id="imgSearchAgain" alt="再検索" class="img_left img_button" />
	<%'【右側】%>
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"), SYS_PORTAL_ID_ORDER) %>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" />
</div>
