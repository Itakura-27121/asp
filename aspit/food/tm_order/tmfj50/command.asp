<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdMail"	    alt="メール受信設定"			title="メール受信設定"			src="<% = G_CON_IMG_CMD_CONF_BASE %>">
	<!--<img class="img_left img_button CommandButton" name="imgCmdSearch"		alt="検索実行"					title="検索実行"				src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdPreview0"	alt="プレビュー・縦"			title="プレビュー・縦"			src="<% = P_CON_IMG_CMD_PREVIEW0 %>">
	<img class="img_left img_button CommandButton" name="imgCmdPreview1"	alt="プレビュー・横"			title="プレビュー・横"			src="<% = P_CON_IMG_CMD_PREVIEW1 %>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"		alt="新規登録"					title="新規登録"				src="<% = G_CON_IMG_CMD_INSERT %>">
	<img class="img_left img_button CommandButton" name="imgCmdShohin"		alt="商品検索"					title="商品検索"				src="<% = P_CON_IMG_CMD_SHOHIN %>">
	<img class="img_left img_button CommandButton" name="imgCmdPattern"		alt="パターン設定"				title="パターン設定"			src="<% = P_CON_IMG_CMD_PATTERN %>">
	<img class="img_left img_button CommandButton" name="imgCmdSample"		alt="サンプル"					title="サンプル"				src="<% = P_CON_IMG_CMD_SAMPLE %>">
	<img class="img_left img_button CommandButton" name="imgCmdSample2"		alt="サンプル２"				title="サンプル２"				src="<% = P_CON_IMG_CMD_SAMPLE %>">
	<img class="img_left img_button CommandButton" name="imgCmdKokubu"		alt="サンプル(仕入先発注用)"	title="サンプル(仕入先発注用)"	src="<% = P_CON_IMG_CMD_KOKUBU %>">-->
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"		alt="更新"						title="更新"					src="<%= G_CON_IMG_CMD_UPDATE %>">
</div>
