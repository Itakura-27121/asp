<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_CONFIG %>" id="imgConfig" alt="<% = P_CON_TITLE_CONFIG %>" class="img_left img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_USER_CONFIG %>" id="imgUserConfig" alt="<% = P_CON_TITLE_USER_CONFIG %>" class="img_left img_nodisp img_button" />
	<%'【右側】%>
	<% Call csCommonCommandButton(P_CON_TITLE, 1, SYS_PORTAL_ID_ANSHIN) %>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" />
</div>
