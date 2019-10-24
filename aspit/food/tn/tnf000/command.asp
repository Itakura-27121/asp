<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"					alt="検索実行"		title="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdHacchuKakutei"			alt="発注確定一覧"	title="発注確定一覧"	src="<% = P_CON_IMG_CMD_HACCHU_KAKUTEI_ICHIRAN %>">
	<img class="img_left img_button CommandButton" name="imgCmdHacchuKakuteiHistory"	alt="発注確定履歴"	title="発注確定履歴"	src="<% = P_CON_IMG_CMD_HACCHU_KAKUTEI_HISTORY %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"		alt="更新"		title="更新"		src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdKakutei"	alt="発注確定"	title="発注確定"	src="<%= P_CON_IMG_CMD_HACCHU_KAKUTEI %>">
</div>
