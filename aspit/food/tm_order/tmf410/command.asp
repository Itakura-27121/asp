<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="検索実行"  src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"	alt="新規登録"  src="<% = G_CON_IMG_CMD_INSERT %>">
	
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新"  src="<% = G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdCheck" alt="確認"  src="<% = G_CON_IMG_CMD_CHECK %>">
	<img class="img_right img_button CommandButton" name="imgCmdCopyCancel"	alt="複写中止"  src="<% = G_CON_IMG_CMD_COPYCANCEL %>">
	<img class="img_right img_button CommandButton" name="imgCmdOBMaster"	alt="オーダーブックマスタ"  src="images/OBMaster.gif">
	<img class="img_right img_button CommandButton" name="imgCmdOBShokuzai"	alt="食材指定"  src="images/OBFoodSelect.gif">
</div>
