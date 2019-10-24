<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: error.asp
'*	版数			: 001
'*	機能概要		: エラー画面表示
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xstrMessage
	xstrMessage = afGetErrorMessage(Request("errorCd"))
%>
<html>
<head>
<%
	'HTMLヘッダの中身作成
	Call asMake_Header()
%>
</head>
<body>
<%
	'HTMLボディの中の本体作成
	Call asMake_Html_Message(xstrMessage, Request("errDetail"), True)
%>
</body>
</html>
