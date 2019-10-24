<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="検索実行"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, apstrStartMode, apintConst_SystemPortalId)
	%>
	<a href="#"><img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" name="imgUpdate" alt="更新" class="img_right img_nodisp img_button"></a>
</div>
