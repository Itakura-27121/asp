<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox divImageBoxRed"><%'複数機能にまたがるので特別に赤%>
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"			alt="検索実行"			title="検索実行"			src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdPreview1"		alt="オーダーブック"	title="オーダーブック"		src="<% = P_CON_IMG_CMD_PREVIEW1 %>">
	<img class="img_left img_button CommandButton" name="imgCmdPreview2"		alt="受注条件一覧"		title="受注条件一覧"		src="<% = P_CON_IMG_CMD_PREVIEW2 %>">
	<img class="img_left img_button CommandButton" name="imgCmdPdfDownload"		alt="PDFダウンロード"	title="PDFダウンロード"		src="<% = P_CON_IMG_CMD_PDFDOWNLOAD %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"			alt="更新"				title="更新"				src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdCsvDownload"	alt="CSVダウンロード"	title="CSVダウンロード"		src="<%= P_CON_IMG_CMD_CSVDOWNLOAD %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdateHistory"	alt="アップロード履歴"	title="アップロード履歴"	src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpload"			alt="アップロード"		title="アップロード"		src="<%= G_CON_IMG_CMD_UPLOAD %>">
</div>
