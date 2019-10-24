<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"		alt="検索実行"			title="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgPreview"        alt="プレビュー"        title="プレビュー"      src="<% = G_CON_IMG_CMD_PREVIEW %>"    />

	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgPdfBase" 	    alt="帳票設定"      	title="帳票設定"			src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase">
	<img class="img_right img_button CommandButton" name="imgCmdKakunin"	alt="確認"				title="確認"				src="<%= G_CON_IMG_CMD_CHECK %>">
	<img class="img_right img_button CommandButton" name="imgCmdExecute"	alt="研修完了処理実行"	title="研修完了処理実行"	src="<%= G_CON_IMG_KENSHUFINISH_EXEC %>">
	<img class="img_right img_button CommandButton" name="imgCmdReturn"		alt="戻る"				title="戻る"				src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgCmdReturn">
</div>
