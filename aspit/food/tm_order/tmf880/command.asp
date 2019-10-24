<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"	alt="新規登録"		src="<% = G_CON_IMG_CMD_INSERT %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" id="imgBackUrl" name="imgBackUrl" alt="戻る" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
	<img class="img_right" name="imgCmdRedirectHaisoPattern"	alt="配送確認カレンダー" src="<%=G_CON_IMG_CMD_CHK_CALENDER %>" onclick="frmCheckCalendar.submit();" style="cursor:pointer">
    
</div>
