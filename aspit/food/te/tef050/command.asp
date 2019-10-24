<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行">
	<img src="<%=G_CON_IMG_CMD_INSERT%>" id="imgInsert" name="imgInsert" class="img_left img_button" alt="新規登録">

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_SHIFT) %>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
	<img src="<%=G_CON_IMG_CMD_MAIL_SEND%>" id="imgMailSend" class="img_right img_button nodisp" alt="メール送信">
	<img src="<%=G_CON_IMG_CMD_CONF_TEIKI_MAIL_SEND%>" id="imgAutoMailSend" class="img_right img_button" alt="定期メール送信設定">
</div>