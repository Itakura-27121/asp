<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="発注基本設定"		src="<% = G_CON_IMG_CMD_ORDER_BASE_SETTING %>">
	<img class="img_left img_button CommandButton" name="imgCmdHatyu"	alt="発注入力項目制御設定"	src="<% = G_CON_IMG_CMD_ORDER_INPUT_SETTING %>">
	<img class="img_left img_button CommandButton" name="imgCmdSyukan"	alt="週間発注入力項目制御設定"		src="<% = G_CON_IMG_CMD_ORDER_WEEK_INPUT_SETTING %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新" src="<%=G_CON_IMG_CMD_UPDATE %>" />
</div>
