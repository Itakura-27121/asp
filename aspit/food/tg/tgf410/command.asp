<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		src="<%= G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgPreview"	alt="記入表出力"	src="<%= G_CON_IMG_CMD_KINYULISTOUTPUT %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton"	id="imgPdfBase" name="imgPdfBase"	alt="帳票設定"	src="<%= G_CON_IMG_CMD_PDF %>">
	<img class="img_right img_button CommandButton"	id="imgUpdate"	name="imgUpdate"	alt="更新"		src="<%= G_CON_IMG_CMD_UPDATE %>">
</div>
