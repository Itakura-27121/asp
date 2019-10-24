<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
<div class="divImageBox divImageBoxRed">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		title="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgUpdate" id="imgUpdate"	alt="更新"	title="更新"	src="<% = G_CON_IMG_CMD_UPDATE %>">
</div>
