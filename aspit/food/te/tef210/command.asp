<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch"      alt="検索実行"          title="検索実行"        src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
    <%'【右側】%>
    <%  
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgCmdUpdate"         alt="更新"              title="更新"            src="<%= G_CON_IMG_CMD_UPDATE %>">
    <img class="img_right img_button CommandButton" name="imgCmdUpdateAndShow"  alt="更新して再表示"    title="更新して再表示"  src="<%= G_CON_IMG_CMD_UPDATE_AND_SHOW %>">
    <img class="img_right img_button CommandButton" name="imgCmdBackToPreURL"   alt="戻る"              title="戻る"            src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>">
</div>
