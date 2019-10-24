<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名: command.asp
'*  機能概要　: コマンド画面を表示
'*  備考　　　:
'*  更新履歴　: Rev.11.11.16 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*            : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" class="img_left img_button" alt="検索実行">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" class="img_left img_button" alt="プレビュー">
	<img src="<%=G_CON_IMG_CMD_ORDERS_RECEIVED_BY_STORE%>" id="imgTenpobetu" class="img_left img_button img_nodisp" alt="店舗別受注状況">
	<img src="<%=G_CON_IMG_CMD_ORDERS_CONTENTS_DISPLAY%>" id="imgJuchuNaiyou" class="img_left img_button img_nodisp" alt="受注明細">    

<!--【右側】一番右に表示されるボタンから書く-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_URIAGE) %>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
	<img src="<%= G_CON_IMG_CMD_DOWNLOAD %>" id="imgDownload" alt="ダウンロード" class="img_right img_button" />
    <img src="<%= G_CON_IMG_CMD_ORDERS_PROSPECTS %>" id="imgJuchuYotei" alt="受注予定照会" class="img_right img_button" >
</div>
