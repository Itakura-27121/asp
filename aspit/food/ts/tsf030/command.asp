<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'*			　  : Rev.15.1.5 データ出力処理追加 by 末永
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" id="idCmdSearch" name="imgCmdSearch"	alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" id="idCmdKenpin" name="imgCmdKenpin"	alt="検品処理"		src="<% = G_CON_IMG_CMD_KENPIN %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<% If apintDataButtonFlg = 1 Then %>
	<img class="img_right img_button CommandButton" id="idCmdData" name="imgCmdData"	alt="データ出力"		src="<% = G_CON_IMG_CMD_DATA_OUTPUT %>">	
	<% End If %>
    <img class="img_right img_button CommandButton" id="idNouhinMeisaisho" name="imgNouhinMeisaisho"	alt="納品/返品明細書"		src="<% = G_CON_IMG_CMD_NOHIN_HENPIN_MEISAISHO %>">

</div>
