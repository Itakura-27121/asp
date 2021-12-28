<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.28 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面表示
'*  備考        :
'*  更新履歴    : Rev11.6.10 新規作成 by 田坂
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="command.asp"-->
<!--#INCLUDE FILE="title.asp"-->

<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="list.asp"-->
<!--#INCLUDE FILE="touroku.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->

<%
'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"

	SESSION("PROCID") = P_CON_PROGRAM_ID
	
	'メイン
	Call asMain

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionCheck_t() Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

    'HTML生成
    Call asMake_Html()
    
    'JavaScript生成
    Call asCreateJavascript()
End Sub	

'************************************************************************
'*  関数名      : asMake_Html 
'*  機能概要    : Html作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev11.6.10 新規作成 by 田坂
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Sub asMake_Html()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
'共通CSSインクルードを行うHTMLヘッダ文を作成
Call csIncludeCommonCssHtmlHeader()

'共通Javascriptインクルードを行うHTMLヘッダ文を作成
Call csIncludeCommonJavascriptHtmlHeader()

%>
<!-- マスタ系共通CSS -->
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">

<!-- 独自CSS -->
<link rel="StyleSheet" type="text/css" href="tmfi10.css?Rev=21.12.28">

<!-- デコード用 -->
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>

<title><%=P_CON_TITLE%></title>
</head>

<body>
    <div class="divHeader">

    	<div class="divCommand">
    		<!-- コマンド部HTML作成 -->
    		<%Call asMakeHtml_Command()%>
    	</div>

    	<div class="divTitle">
    		<!-- タイトル部HTML作成 -->
    		<%Call asMakeHtml_Title()%>
    	</div>

    </div>

<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">

    <div class="divMain">
<%
        '各画面HTML生成
    	Call asMakehtml_List()
    	Call asMakehtml_Touroku() 
    	Call asMakehtml_Kensaku()
%>
    </div>

    <!-- 共通Divを書き出すHTML文を作成 -->
    <%Call csCommonDivHtml()%>

    <div id="divDummy">
    </div>
    <input type="hidden" id="hid_CheckedCode_default" name="hid_CheckedCode_default" value="">
</body>
</form>
</html>
<%
End Sub
%>

