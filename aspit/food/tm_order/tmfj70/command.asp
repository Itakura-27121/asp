<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    :  Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"		alt="検索実行"			title="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdSupport"		alt="マスタ作成支援"	title="マスタ作成支援"	src="<% = G_CON_IMG_CMD_MSTSUPPORT %>">
	<img class="img_left img_button CommandButton" name="imgCmdPatternName"	alt="パターン名称設定"	title="パターン名称設定"	src="<% = G_CON_IMG_CMD_PATTERN_CONFIG %>">

	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"		alt="更新"  title="更新"	src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdate_Jisseki"		alt="更新"  title="更新"	src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdSupportCancel"	alt="マスタ作成支援中止"  title="マスタ作成支援中止"    src="<% = G_CON_IMG_CMD_MSTSUPPORTCANCEL %>">
	<img class="img_right img_button CommandButton" name="imgCmdBack"     alt="戻る" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>">

</div>
