<!-- common.asp Rev 22.7.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.18 新規作成 by T.Yamamura
'*          　    : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************

'************************************************************************
' 変数定義
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "予算実績表（月別）" ' プログラム名

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
<%
'*** 共通JavaScript読込 ***
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csIncludeDetailAnalyzeJavascriptHtmlHeader()
Call csSetCookieDdown
Call csGetCookie
Call csSetCookie
Call csIncludeCommonJavascript_Ta()
%>
<title><%= P_CON_TITLE %></title>
</head>

<%  'メイン処理呼び出し
	Call asMain 


Sub asMain()
%>

<body onload="Kensaku();">
<div id="idDivMain"> 
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle" style="width:840px;">
		<%'タイトル用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>
<div class="divMain">
	<%'検索部作成%>
	<div id="divKensaku" style="width:840px;">
		<% Call asKensakuMain() %>
	</div>
	<%'明細部%>
	<div id="divMeisai" style="width:890px;">
	</div>

	<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	<div id="divMeisaiForPDF" style="width:100%;">
	</div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>
</div>
    
<%'ポップアップ時背景 & カレンダー%>
<%Call csCommonDivHtml()%>
  
<%'詳細分析レイヤー表示用HTML呼び出し%>
<%Call csDetailAnalyzeDivHtml()%>
</div>
</body>
<script Language="JavaScript">
<!--
function Kensaku() {
	// 検索実行フラグが1の場合、検索処理を実行する
	if(frmKensaku.hidNextSearchExecuteFlg.value == 1){
		DelayExecute("asjPrepareExecute('4')");
	}
}
-->
</script>
</html>
<%
End Sub
%>
