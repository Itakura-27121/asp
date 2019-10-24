<!-- pattern_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View.asp
'*	機能概要		: 売上データダウンロード：売上データパターン設定HTML
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************

Sub asCreatePatternHtml(ByVal vStep)
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml
'*	機能概要		: 売上データパターン設定の処理画面作成
'*	引数			: ByVal vStep：ステップ1～3の区分
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xLblShoriMode
	If vStep = 2 Or vStep = 3 Then
		Select Case CStr(Request("hidShoriMode"))
		Case "1"
			xLblShoriMode = "(編集)"
		Case "2"
			xLblShoriMode = "(複写)"
		Case Else
			xLblShoriMode = ""
		End Select
	Else
		xLblShoriMode = ""
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tafa60/tafa60.css?20160901a">
<title><% = apstrTitle %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tafa60/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle"><% apstrTitle = apstrTitle & xLblShoriMode %>
	<!--#INCLUDE FILE="../tafa60/title.asp"-->
	</div>

</div>

<div class="divMain">
	<%
	Select Case vStep
	Case 1
		Call asCreatePatternHtml_1()
	Case 2
		Call asCreatePatternHtml_2()
	Case 3
		Call asCreatePatternHtml_3()
	End Select
	%>
</div>
<%
	'共通使用div読込み用
	Call csCommonDivHtml()
	
	'JavaScript関連
	Call asCreatePatternJavascript(vStep)
%>
</body>
</html>
<%
End Sub
%>
