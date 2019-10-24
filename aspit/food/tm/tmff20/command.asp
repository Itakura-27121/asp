<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名　: command.asp
'*  版数　　　　: 001
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2012/11/01 Rev12.11.1 新規作成 by 井上
'************************************************************************
%>
<div class="divImageBox divImageBox_tf">
	<%'【右側】%>
	<%' 共通関数で閉じる(戻る)、ヘルプボタンを表示%>
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_KOGUCHI) %>
	<img src="<%=G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_button" />
</div>