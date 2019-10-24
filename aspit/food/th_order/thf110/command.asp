<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	            alt="検索実行"		   src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdOrderEnteredSearch"	alt="発注入力済検索"   src="<% = G_CON_IMG_CMD_ORDER_ENTERED_SEARCH %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(apSpec.strTitleBrowser, Trim(Cstr(Request("hidStartMode"))), apSpec.lngSystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"                         alt="更新"            src="<% = G_CON_IMG_CMD_UPDATE %>">
    <%If apHatchuJokenSetteiButtonDisplayFlag Then %>
        <%If afIsTransitionFromTHF010 Then%>
	        <img class="img_right img_button CommandButton" name="imgCmdOrderConditionSetting" id="imgCmdOrderConditionSetting" alt="発注条件設定へ戻る" src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>">
        <%Else%>
	        <img class="img_right img_button CommandButton" name="imgCmdOrderConditionSetting" id="imgCmdOrderConditionSetting" alt="発注条件設定"       src="<% = G_CON_IMG_CMD_ORDER_CONDITION_SETTING %>">
        <%End If%>
    <%End If %>
</div>
