<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*	更新履歴		: 2012/3/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_INSERT %>" id="imgNew" alt="新規登録" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_SEARCH_AGAIN %>" id="imgSearchAgain" alt="再検索" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_BUSHO_MASTER %>" id="imgBushoMaster" alt="部署マスタ" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" alt="検索実行" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_COPY %>" id="imgCopy_TenpoBusho" alt="複写登録" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_COPY %>" id="imgCopy" alt="複写登録" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_SET %>" id="imgSet" alt="部署上位設定" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_TENPO_BUSHO_SETTEI_MASTER %>" id="imgTenpoBushoSetteiMaster" alt="店舗部署設定マスタ" class="img_left img_button" />
	<%'【右側】%>
	<% Call csCommonCommandButton(agstrTitle, Request("hidStartMode"), SYS_PORTAL_ID_KINTAI) %>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgBusyoDelete" alt="削除" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgInsert" alt="更新" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgBusyoInsert" alt="更新" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgBusyoUpdate" alt="更新" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgTenpoBushoUpdate" alt="更新" class="img_right img_nodisp img_button" />
</div>
