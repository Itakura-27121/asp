<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdHaisoShimejikan_Sp"	alt="配送・締時間設定(臨時)"		src="<% = G_CON_IMG_CMD_HS_SETTEI_SP %>">
	<img class="img_right img_button CommandButton" name="imgCmdHaisoCheckCalendar"	alt="配送確認ｶﾚﾝﾀﾞ"	                src="<% = G_CON_IMG_CMD_CHK_CALENDER %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新"                          src="<% = G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdCheck" alt="確認"                           src="<% = G_CON_IMG_CMD_CHECK %>">
	<img class="img_right img_button CommandButton" name="imgCmdCopyCancel"	alt="複写中止"                  src="<% = G_CON_IMG_CMD_COPYCANCEL %>">
</div>
