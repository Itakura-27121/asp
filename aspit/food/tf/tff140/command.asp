<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%= G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" class="img_left img_button img_nodisp img_tff140" alt="検索実行">
<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_SHIFT) %>
	<img src="<%= G_CON_IMG_CMD_SHIMERELEASE %>" id="imgShimeRelease" class="img_right img_button img_nodisp img_tff140" alt="締実行(解除)">
	<img src="<%= G_CON_IMG_CMD_SIMEEXECUTE %>"  id="imgShimeExe"     class="img_right img_button img_nodisp img_tff140" alt="締実行">
</div>