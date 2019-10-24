<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(apSpec.strTitleBrowser, Trim(Cstr(Request("hidStartMode"))), apSpec.lngSystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdWeekOrderInput"  alt="週間発注入力"     src="<%= G_CON_IMG_CMD_WEEK_ORDER_INPUT%>">
	<img class="img_right img_button CommandButton" name="imgCmdOrderInput"  	 alt="発注入力"     	src="<%= G_CON_IMG_CMD_ORDER_INPUT%>">
	<img class="img_right img_button CommandButton" name="imgCmdOrderView"  	 alt="発注状況一覧"     src="<%= G_CON_IMG_CMD_ORDER_STATUS_LIST%>">
</div>
