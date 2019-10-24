<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>	
	<img class="img_left img_button CommandButton" name="imgCmdPreview"     alt="プレビュー"    src="<%= G_CON_IMG_CMD_PREVIEW%>">	
	<img class="img_left img_button CommandButton" name="imgCmdSearch"      alt="仕入先一覧表示"src="<%= G_CON_IMG_CMD_SIIRE_ICHIRAN %>">	
	<img class="img_left img_button CommandButton" name="imgCmdSearchTitle" alt="検索実行"      src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"	    alt="新規登録"      src="<%= G_CON_IMG_CMD_INSERT %>">	
	<%'【右側】%>
	<% Call csCommonCommandButton(P_CON_TITLE_BROWSER, Left(Trim(Cstr(Request("hidStartMode"))),1), apintConst_SystemPortalId) %>
	<img class="img_right img_button CommandButton" name="imgCmdBack"      alt="戻る"           src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">	
	<img class="img_right img_button CommandButton" name="imgCmdPDF"       alt="帳票設定"       src="<%= G_CON_IMG_CMD_PDF%>">
	<img class="img_right img_button CommandButton" name="imgCmdObMaster"  alt="オーダーブックマスタ"  src="<%= G_CON_IMG_CMD_OBMASTER%>">
	<img class="img_right img_button CommandButton" name="imgCmdTitle"     alt="タイトル登録"   src="<%= G_CON_IMG_CMD_TITLE_TOUROKU%>">	
</div>
