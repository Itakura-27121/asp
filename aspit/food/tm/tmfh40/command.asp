<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
<div class="divImageBox divImageBoxRed"><%'複数機能にまたがるので特別に赤%>
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="検索実行"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdKakutei"  alt="確定" src="<%= G_CON_IMG_CMD_KAKUTEI %>">
	<img class="img_right img_button CommandButton" name="imgCmdKakunin"  alt="確認" src="<%= G_CON_IMG_CMD_CHECK %>">
	<img class="img_right img_button CommandButton" name="imgCmdBack"     alt="戻る" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>">
</div>
