<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="検索実行"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
    <img class="img_right img_button CommandButton" name="imgBackToPreUrl"     alt="戻る"         src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>">
	<img class="img_right img_button CommandButton" name="imgCmdHaikiIchiran"  alt="廃棄一覧"     src="<%= P_CON_IMG_CMD_HAIKI_ICHIRAN %>">
	<img class="img_right img_button CommandButton"	name="imgUpdate"	       alt="更新"		  src="<%= G_CON_IMG_CMD_UPDATE %>">
</div>
