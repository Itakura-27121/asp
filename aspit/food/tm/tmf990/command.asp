<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdJoken"		alt="条件設定"			title="条件設定"		src="<% = G_CON_IMG_CMD_INPUT_JYOKEN %>">
	<%'【右側】%>	
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdDownload" alt="ダウンロード"		title="ダウンロード"	src="<%= G_CON_IMG_CMD_DOWNLOAD %>">
    <img class="img_right img_button CommandButton" name="imgCmdUpload"	  alt="アップロード"	   title="アップロード"  src="<%= G_CON_IMG_CMD_UPLOAD %>">	

</div>
