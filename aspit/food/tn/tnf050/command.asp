<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" id="imgCmdSearch"  name="imgCmdSearch"	alt="検索実行" title="検索実行"	src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" id="imgCmdUpdate" name="imgCmdUpdate"	alt="更新" title="更新"	src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" id="imgCmdCheck"  name="imgCmdCheck" 	alt="確認" title="確認"	src="<% = G_CON_IMG_CMD_CHECK %>">
	<img class="img_right img_button CommandButton" id="imgCmdBack"   name="imgCmdBack"    	alt="戻る" title="戻る"	src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
	
</div>
