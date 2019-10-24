<!-- common.asp Rev 11.6.16 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="js_common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->

<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
  'メイン処理呼び出し
	Call asMain %>	
<%
Sub asMain()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">

<%
'*** 共通JavaScript/CSS の読込 ***
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csGetCookie
Call csSetCookie
Call ckSetCookie

'*** 個別JavaScript の読込 ***
Call asCreateJavascript()

	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<title>売上日報</title>
</head>
<body style="margin:0px; padding:0px;">

<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle" style="width:820px;">
		<%'タイトル用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>

<div class="divMain">
	<%'検索部%>
	<div id="divKensaku" align="center" style=" width:820px; background-color:white;">
		<%Call asMain_Kensaku()%>
	</div>
	<%'明細部%>
	<div id="divMeisai" style="width:100%;">
	</div>
	<%'PDF出力用%>
	<div id="divMeisai_PDF" style="width:100%;">
	</div>
	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>
</div>

<%'ポップアップ時背景 & カレンダー%>
<%Call csCommonDivHtml()%>

<%'【POPUP】店舗検索画面%>
<%Call csCreateTenpoMultiSearchHtml(50, 50)%>

</body>
</html>
<%
End Sub
%>