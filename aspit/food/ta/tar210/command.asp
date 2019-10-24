<!-- command.asp Rev 11.7.18 -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
Dim xDispCount		'画面表示の遷移回数カウント用
Dim xCookieCount	'保存cookie特定用
'hiddenで設定されたPOSTデータより、xCookieCount、xDispCountを戻り値として返します
Call cfMoveCount(xCookieCount,xDispCount)

%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" 
	     class="img_left img_button" alt="検索実行" onclick="asjPrepareExecute(1);">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" 
	     class="img_left img_button" alt="プレビュー" onclick="asjPrepareExecute(2);">
	<img src="<%=G_CON_IMG_CMD_GRAPH%>" id="imgGraph" name="imgGraph" class="img_left img_button" alt="グラフ出力" onclick="asjPrepareExecute(3);">
	<img src="<%=G_CON_IMG_CMD_DETAILANALYZE%>" id="imgDetail" name="imgDetail" alt="詳細分析" 
	     class="img_left img_button" style="display:none;">

<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"), SYS_PORTAL_ID_URIAGE)
	'設定ﾎﾞﾀﾝ表示　%>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgBase" alt="帳票設定" class="img_right img_button">
<%'戻るﾎﾞﾀﾝ表示
	Call csBackCommandButton("frmKensaku",xDispCount)
%>
</div>
<%
'セッションチェック用hidden項目
Call csSessionCheck_hiddenHtml()
'個別JavaScript読み込み
Call asCreateJavascript_command
%>
