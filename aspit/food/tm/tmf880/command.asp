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
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"	alt="新規登録"		src="<% = G_CON_IMG_CMD_INSERT %>">
	<img class="img_left img_button CommandButton" name="imgCmdShohin"	alt="商品検索"		src="<% = P_CON_IMG_CMD_SHOHIN %>">
	<img class="img_left img_button CommandButton" name="imgCmdPattern"	alt="パターン設定"	src="<% = P_CON_IMG_CMD_PATTERN %>">
	<img class="img_left img_button CommandButton" name="imgCmdSample"	alt="サンプル"		src="<% = P_CON_IMG_CMD_SAMPLE %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
</div>
