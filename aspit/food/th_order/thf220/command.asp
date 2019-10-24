<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton"  name="imgCmdUpload"		        alt="アップロード"		             title='アップロード'                   src="<% = G_CON_IMG_CMD_UPLOAD %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdFileLayoutDownload" alt="ファイルレイアウトダウンロード" title='ファイルレイアウトダウンロード' src="<% = G_CON_IMG_CMD_FILEDOWNLOAD %>">
	<img class="img_right img_button CommandButton" id='idCmdUploadHistory' name="imgCmdUploadHistory"      alt="アップロード履歴検索"           title='アップロード履歴検索'           src="<% = G_CON_IMG_CMD_UPLOAD_HISTORY %>">
</div>
