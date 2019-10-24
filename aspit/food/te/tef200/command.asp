<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行">

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, 3, SYS_PORTAL_ID_SHIFT) %>
	<img src="<%= G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_button img_right img_nodisp">
</div>