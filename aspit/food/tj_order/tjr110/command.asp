<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgPreviewAll" alt="発行済み分を含む全件を出力します"  src="<%= G_CON_IMG_CMD_PREVIEW_ALL%>">
	<img class="img_left img_button CommandButton" name="imgPreviewYet" alt="未発行分のみ出力します"            src="<%= G_CON_IMG_CMD_PREVIEW_YET%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" id="imgBackUrl" name="imgBackUrl" alt="戻る" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
	<img class="img_right img_button CommandButton" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" src="<%= G_CON_IMG_CMD_PDF%>">
</div>
