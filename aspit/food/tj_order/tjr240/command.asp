<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"		    alt="検索実行"					title="検索実行"				src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdPreview"	        alt="プレビュー"			    title="プレビュー"			    src="<% = G_CON_IMG_CMD_PREVIEW %>">
	<img class="img_left img_button CommandButton" name="imgCmdOrdersByStore"	alt="店舗別受注状況"		    title="店舗別受注状況"			src="<% = G_CON_IMG_CMD_ORDERS_RECEIVED_BY_STORE %>">
	<img class="img_left img_button CommandButton" name="imgCmdOrdersContents"	alt="受注明細"		            title="受注明細"			    src="<% = G_CON_IMG_CMD_ORDERS_CONTENTS_DISPLAY %>">
    
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button" id="imgPdfBase" name="imgPdfBase"         alt="帳票設定"          title="帳票設定"            src="<%=G_CON_IMG_CMD_PDF%>">
	<img class="img_right img_button CommandButton" name="imgCmdDownload"		alt="ダウンロード"		title="ダウンロード"		src="<%= G_CON_IMG_CMD_DOWNLOAD %>">
    <img class="img_right img_button"               name="imgCmdOrdersInquiry"  alt="受注照会"          title="受注照会"            src="<% = G_CON_IMG_CMD_ORDERS_INQUIRY %>">
</div>
