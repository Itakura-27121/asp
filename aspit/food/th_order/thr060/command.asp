<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdPreview"  alt="プレビュー"     src="<%= G_CON_IMG_CMD_PREVIEW%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
    %>
    <%'帳票設定ボタン表示 %>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
    <%'ダウンロードボタン表示 %>
    <img src="<% = G_CON_IMG_CMD_DOWNLOAD %>" name="imgCmdDownload" alt="ダウンロード" class="img_right img_button CommandButton" />
	
</div>
