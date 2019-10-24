<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<%'【右側】%>
	<%
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUploadHistory" alt="ｱｯﾌﾟﾛｰﾄﾞ履歴" src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY%>">
</div>
