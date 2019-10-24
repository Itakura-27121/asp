<!-- Rev 11.11.4 default_View.asp -->

<%
'************************************************************************
'*  ファイル名	: default_View.asp
'*  版数		: 001
'*  機能概要	: 初期表示画面のロジック処理
'*  備考		: 
'*  更新履歴　　: Rev 11.11.4 新規作成 by 高木
'************************************************************************
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名		: Sub asCreateDefaultHtml()
'*  版数		: 001
'*  機能概要	: 初期表示画面のHTML作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴　　: Rev 11.11.4 新規作成 by 高木
'************************************************************************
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
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
Call csCreateTenpoMultiSearchIncludeHtml()
Call csFixKeyCookie()

'表示画面別のヘッダファイル
If apstrMessage = "" Then
	Select Case apintDefault_ShoriMode
		Case 0, 1 '検索条件画面
			Call asCreateDLJyokenJavascript()
		Case 2 'パターン設定画面
					
		Case 3 'ダウンロード画面
			Call asCreateDownloadJavascript()
	End Select
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS%>">
<title>会計連携ダウンロード</title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tsf230/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../tsf230/title.asp"-->
	</div>

</div>

<div class="divMain">
	
	<%
	If apstrMessage = "" Then
		Select Case apintDefault_ShoriMode
			Case 0, 1
				'--- 会計DLﾊﾟﾀｰﾝ ﾃﾞｰﾀの有無
				If apintDefault_ShoriMode = 0 or apintDefault_ShoriMode = 1 Then
					'--- ﾃﾞｰﾀがあればﾀﾞｳﾝﾛｰﾄﾞ用画面表示
					Call asCreateDLjyokenHtml()
				Else
					'--- ﾃﾞｰﾀがなければﾊﾟﾀｰﾝ設定用画面表示
''					Call asCreatePatternKensakuHtml()
				End If
				
			Case 2
				'パターン設定画面
				
			Case 3
				'ダウンロード画面
				Call asCreateDownloadHtml()
		End Select
	Else
		Call asMake_MessageHtml(apstrMessage)
	End If
	%>

</div>

</body>
</html>
<%	
End Sub
%>