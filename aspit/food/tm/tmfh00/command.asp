<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox divImageBoxRed"><%'複数機能にまたがるので特別に赤%>
	<%'【左側】%>
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdateHistory"	alt="アップロード履歴"	title="アップロード履歴"	src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpload"			alt="アップロード"		title="アップロード"		src="<%= G_CON_IMG_CMD_UPLOAD %>">
</div>
