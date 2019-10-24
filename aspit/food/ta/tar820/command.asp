<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xCookieCount
Dim xDispCount
	'画面表示カウントを取得
	Call cfMoveCount(xCookieCount, xDispCount)
%>
<div class="divImageBox">
	<%'【左側】ボタンなし %>
	<%'【右側】%>
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"), SYS_PORTAL_ID_URIAGE) %>
	<img src="<% = G_CON_IMG_CMD_DOWNLOAD %>" id="imgDownload" alt="ダウンロード" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_PREVIEW %>" id="imgPreview" alt="プレビュー" class="img_right img_nodisp img_button" />
	<% Call csBackCommandButton("frmMain",xDispCount) %>
</div>
