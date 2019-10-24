<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】ボタンなし %>
	<%'【右側】%>
	<% Call csCommonCommandButton(apstrTitle, Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_URIAGE) %>
	<img src="<% = G_CON_IMG_CMD_DOWNLOAD %>"          id="imgCmdDownload"        name="imgCmdDownload"        alt="ダウンロード" class="img_right img_button img_nodisp" />
</div>
