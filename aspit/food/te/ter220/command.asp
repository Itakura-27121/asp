<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton"  name="imgCmdPreview"	alt="プレビュー"	title="プレビュー"	src="<% = G_CON_IMG_CMD_PREVIEW %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgPdfBase" 	    alt="帳票設定"  title="帳票設定"	src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase">
</div>
