<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_INPUT_JYOKEN %>" id="imgConfig" alt="条件設定" class="img_left img_button"
	 onclick="frmReload.hidDispMode.value=0;frmReload.submit();" />
	<img src="<% = G_CON_IMG_CMD_PATTERN_CONFIG %>" id="imgPatternConfig" alt="パターン設定" class="img_left img_button"
	 onclick="frmReload.hidDispMode.value=1;frmReload.submit();" />
	<%'【右側】%>
	<% Call csCommonCommandButton(apstrTitle, Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_SHIIRE) %>
	<img src="<% = G_CON_IMG_CMD_DOWNLOAD %>" id="imgDownload" alt="ダウンロード" class="img_right img_button img_nodisp" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_button img_nodisp" />
</div>
<!-- 再読込み -->
<form name="frmReload" action="default.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidDispMode">
	<input type="hidden" name="hidShoriMode"  value="0">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
