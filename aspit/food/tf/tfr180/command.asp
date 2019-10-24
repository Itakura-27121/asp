<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンドボタン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button img_nodisp" alt="検索実行">

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_KOGUCHI) %>
</div>
