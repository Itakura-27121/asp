<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="検索実行"  title="検索実行"    src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<%If apintReqTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then 
	    '※『発注入力済み検索』は通常発注時のみ表示%>
	    <img class="img_left img_button CommandButton" name="imgCmdOrderEnteredSearch"	alt="発注入力済検索" title="発注入力済検索"   src="<% = G_CON_IMG_CMD_ORDER_ENTERED_SEARCH %>">
	<%End If %>
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(apSpec.strTitleBrowser, Trim(Cstr(Request("hidStartMode"))), apSpec.lngSystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新"  title="更新"    src="<% = G_CON_IMG_CMD_UPDATE %>">
    
    <%If afIsTransitionFromTHF010 Then%>
	    <img class="img_right img_button CommandButton" name="imgCmdOrderConditionSetting" id="imgCmdOrderConditionSetting" alt="発注条件設定へ戻る"    title="発注条件設定へ戻る" src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>">
    <%Else%>
        <%If apHatchuJokenSetteiButtonDisplayFlag Then %>
	        <img class="img_right img_button CommandButton" name="imgCmdOrderConditionSetting" id="imgCmdOrderConditionSetting" alt="発注条件設定" title="発注条件設定"       src="<% = G_CON_IMG_CMD_ORDER_CONDITION_SETTING %>">
        <%End If%>
    <%End If %>
    
    <%If afIsTransitionFromTHF100 Then%>
	    <img class="img_right img_button CommandButton" name="imgCmdOrderStatusList"       id="imgCmdOrderStatusList"       alt="発注状況一覧へ戻る"   title="発注状況一覧へ戻る" src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>">
    <%Else%>
        <%If apHatchuJokyoIchiranButtonDisplayFlag Then %>
	        <img class="img_right img_button CommandButton" name="imgCmdOrderStatusList"       id="imgCmdOrderStatusList"       alt="発注状況一覧"  title="発注状況一覧"       src="<% = G_CON_IMG_CMD_ORDER_STATUS_LIST %>">
        <%End If%>
    <%End If %>
</div>
