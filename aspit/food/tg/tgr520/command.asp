<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>	
	<img class="img_left img_button CommandButton" name="imgCmdPreview"     alt="プレビュー"    src="<%= G_CON_IMG_CMD_PREVIEW%>">	
	<img class="img_left img_button CommandButton" name="imgCmdSearch"      alt="仕入先一覧表示"src="<%= G_CON_IMG_CMD_SIIRE_ICHIRAN %>">
	<%'【右側】%>
	<% Call csCommonCommandButton(P_CON_TITLE_BROWSER, Left(Trim(Cstr(Request("hidStartMode"))),1), apintConst_SystemPortalId) %>
	<img class="img_right img_button CommandButton" id="imgPdfBase" name="imgPdfBase"       alt="帳票設定"       src="<%= G_CON_IMG_CMD_PDF%>">
</div>
