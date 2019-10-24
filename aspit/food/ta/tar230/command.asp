<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.26 新規作成 by 池松
'************************************************************************

	'画面表示カウントを取得
	Dim xCookieCount
	Dim xDispCount
	Call cfMoveCount(xCookieCount,xDispCount)	
	
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" 
		 alt="検索実行" onclick="asjPrepareExecute(1);">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" class="img_left img_button" 
		 alt="プレビュー" onclick="asjPrepareExecute(2);">
	<img src="<%=G_CON_IMG_CMD_GRAPH%>" id="imgGraph" name="imgGraph" alt="グラフ出力"
		 class="img_left img_button" onclick="asjPrepareExecute(3);"> 
	<img src="<%=G_CON_IMG_CMD_DETAILANALYZE%>" id="imgDetail" name="imgDetail" alt="詳細分析" 
	     class="img_left img_button" style="display:none;">
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_URIAGE)
	'設定ﾎﾞﾀﾝ表示　%>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
	<%'戻るﾎﾞﾀﾝ表示
	Call csBackCommandButton("frmKensaku",xDispCount) %>
</div>
