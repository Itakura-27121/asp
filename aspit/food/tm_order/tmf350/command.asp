<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="検索実行"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<img class="img_left img_button CommandButton" name="imgCmdHukusya" alt="複写登録" src="<%= G_CON_IMG_CMD_COPY%>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
    <img class="img_right img_button CommandButton" name="imgCmdEndDaySettei" alt="取扱終了設定" title="取扱終了設定"
     src="<% cwStr(G_CON_IMG_CMD_TENPO_ENDDAYSETTEI) %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新" src="<%=G_CON_IMG_CMD_UPDATE %>" />
	<img class="img_right img_button CommandButton" name="imgCmdReturn" alt="戻る" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
</div>
