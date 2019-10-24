<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.2 新規作成 by 佐藤
'*			　　　: Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************
	'画面表示カウントを取得
	Dim xDispCount
	Dim xCookieCount
	'--- カウント取得関数実行（画面遷移処理）
	Call cfMoveCount(xCookieCount,xDispCount)	

%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行" onclick="asjPrepareExecute(1);">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" class="img_left img_button" alt="プレビュー" onclick="asjPrepareExecute(2);">
<!--
	<img src="<%=G_CON_IMG_CMD_DETAILANALYZE%>" id="imgDetail" class="img_left img_button" alt="詳細分析">
-->

<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_URIAGE)
	'設定ﾎﾞﾀﾝ表示　%>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">

  <%'戻るﾎﾞﾀﾝ表示
	Call csBackCommandButton("frmKensaku",xDispCount)
  %>

</div>
<!--#INCLUDE FILE="command_js.asp"-->
