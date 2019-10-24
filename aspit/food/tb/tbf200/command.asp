<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*  更新履歴		: Rev 11.5.11  新規作成 by 鈴木
'*					: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*                  : Rev 16.10.24 No.16_018 アマノタイムプロ連携(#240) by 藤本
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img src="<% = G_CON_IMG_CMD_INPUT_JYOKEN %>" id="imgConfig" alt="条件設定" class="img_left img_button"
	 onclick="frmReload.hidDispMode.value=<% cwStr(P_CON_DISP_MODE_DL_JOKEN) %>;frmReload.submit();" />
	<img src="<% = G_CON_IMG_CMD_PATTERN_CONFIG %>" id="imgPatternConfig" alt="パターン設定" class="img_left img_button"
	 onclick="frmReload.hidDispMode.value=<% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;frmReload.submit();" />
	<img src="<% = G_CON_IMG_CMD_CONVERT_CONFIG %>" id="imgConvertConfig" alt="変換表設定" class="img_left img_button"
	 onclick="frmReload.hidDispMode.value=<% cwStr(P_CON_DISP_MODE_CONVERT_SETTING) %>;frmReload.submit();" />
	<%'【右側】%>
	<% Call csCommonCommandButton(apstrTitle, Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_KINTAI) %>
<%
	If apblnShowDownloadBtn Then
%>
    <img src="<% cwStr(G_CON_IMG_CMD_DOWNLOAD_EXECUTE_HISTORY) %>" id="imgCmdDownloadExecuteHistory" name="imgCmdDownloadExecuteHistory" alt="ダウンロード実行履歴" title="ダウンロード実行履歴"  class="img_right img_button">
	<img src="<% = G_CON_IMG_CMD_DOWNLOAD %>" id="imgDownload" alt="ダウンロード" class="img_right img_button" />
<%
	End If
%>
<%
	If apblnShowDeleteBtn Then
%>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_button" />
<%
	End If
%>
<%
	If apblnShowUpdateBtn Then
%>
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_button" />
<%
	End If
%>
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
