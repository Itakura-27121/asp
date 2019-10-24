<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 12.12.17-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tff140/const.asp"-->
<!--#INCLUDE FILE="../tff140/command_js.asp"-->
<!--#INCLUDE FILE="../tff140/common_js.asp"-->
<!--#INCLUDE FILE="../tff140/kensaku.asp"-->
<!--#INCLUDE FILE="../tff140/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tff140/title_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
	SESSION("PROCID") = "TFF140"

	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()
%>


<%
Sub asMain()
'************************************************************************
'*  関数名　　　: Sub asMain()
'*  機能概要　　: 初期表示メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

	'ｴﾗｰｺｰﾄﾞの設定
	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = 99
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(default.asp):" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If

	'検索部ﾃﾞｰﾀ取得
	If Not afMain_Kensaku() Then
		'DB接続解除
		Call cfCloseDatabase()
		Exit Sub
	End If

	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名　　　: Sub asCreateDefaultHtml()
'*  機能概要　　: 初期表示画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xWidthStyle
Dim xWidthStyle2

	xWidthStyle  = "width:600px;"
	xWidthStyle2 = "width:800px;"
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()

'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asJavaScript_Command()
	Call asJavaScript_Common()
	Call asJavaScript_Title()
	Call asJavaScript_Kensaku()
End If
%>
<script language="javascript">
<!--
	history.forward(); 
//-->
</script>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TF_CSS %>">
<link rel="StyleSheet" type="text/css" href="tff140.css">
<title><%= P_CON_TITLE %></title>
</head>


<body>

<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tff140/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="<%=xWidthStyle%>">
		<!--#INCLUDE FILE="../tff140/title.asp"-->
	</div>

</div>


<div class="divMain" id="divKensakuMeisai">
<%	If apintErrCd = 0 Then%>
	<%'検索部%>
	<div id="divKensakuFrame" class="divKensakuFrame" style="<%=xWidthStyle%>height:auto;">
		<%Call asMakeHtml_Kensaku()%>
	</div>
<%	Else
	'ｴﾗｰ時
		Call asMakeErrorHtml()
	End If%>

	<%'EXE実行DIV%>
	<div id="divShimeExe" class="nodisp" style="<%=xWidthStyle2%>height:auto;"></div>

	<%'明細部%>
	<div id="divMeisai_meisai" style="<%=xWidthStyle2%>height:auto;"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>

<%
Call csCommonDivHtml()			'共通使用div読込み用
%>
</div>

</body>
</html>
<%
End Sub
%>
