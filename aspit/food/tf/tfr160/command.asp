<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" class="img_left img_button" alt="プレビュー">
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	<img src="<%=G_CON_IMG_CMD_DOWNLOAD%>" id="imgDownload" name="imgDownload" class="img_left img_button" alt="ダウンロード">
	<% End If %>

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_KOGUCHI) %>
    <!--設定ボタン表示-->
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
</div>
