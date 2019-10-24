<!-- command.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 11.6.16
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : Rev 11.6.16 新規作成 by T.Yamamura
'************************************************************************
	apstrProgFolder = LCase(SESSION("PROCID"))
	'画面表示カウントを取得
	Dim xDispCount
	Dim xCookieCount
	'--- カウント取得関数実行（画面遷移処理）
	Call cfMoveCount(xCookieCount,xDispCount)	
%>
<div class="divImageBox">
<%'【左側】%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" alt="検索実行" border="0" class="img_button img_left" onclick="afPreview('0');"></a>
	<% If Session("LogonDevice") = G_CON_IPHONE Or Session("LogonDevice") =G_CON_ANDROID_PHONE Then %>
	<% Else %>
	<a href="#"><img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" alt="プレビュー" border="0" style="float: left;" onclick="afPreview('1');"></a>
	<a href="#"><img src="<%=G_CON_IMG_CMD_DETAILANALYZE%>" id="imgDetail" name="imgDetail" alt="詳細分析" border="0" style="float: left;"></a>
    <% End If %>	
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton("売上日報",Request("hidStartMode"),1)
  %>
	<% If Session("LogonDevice") = G_CON_IPHONE Or Session("LogonDevice") =G_CON_ANDROID_PHONE Then %>
	<% Else %>
  <%'設定ﾎﾞﾀﾝ表示%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgBase" border="0" alt="帳票設定" style="float: right;"></a>
    <% End If %>	
  <%'戻るﾎﾞﾀﾝ表示
	Call csBackCommandButton("frmKensaku",xDispCount)
  %>
</div>