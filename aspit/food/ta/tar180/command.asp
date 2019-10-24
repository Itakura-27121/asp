<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
Dim xCookieCount
Dim xDispCount

	'画面表示カウントを取得
	Call cfMoveCount(xCookieCount,xDispCount)
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" class="img_left img_button" alt="プレビュー">
	<img src="<%=G_CON_IMG_CMD_GRAPH%>" id="imgGraph" name="imgGraph" class="img_left img_button" alt="グラフ出力">
	<img src="<%=G_CON_IMG_CMD_DETAILANALYZE%>" id="imgDetail" name="imgDatail" class="img_left img_button" alt="詳細分析">

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_URIAGE) %>
    <!--設定ボタン表示-->
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
	<!-- 戻るﾎﾞﾀﾝ表示 -->
	<%Call csBackCommandButton("frmKensaku",xDispCount)%>
</div>
