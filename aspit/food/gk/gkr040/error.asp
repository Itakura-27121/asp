<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　　　: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*  　　　　　　　: Rev 12.1.7 店舗絞込機能追加 by 神田
'************************************************************************
%>
<%
Dim xMessage

	Select Case CStr(Request("errorCd"))
		Case "1"
			xMessage = "仕入先関連に必要なデータが存在しませんでした"
		Case "2"
			xMessage = "締日を取得できませんでした"
		Case "3"
			xMessage = "店舗マスタにデータがありませんでした"
		Case "99"
		'データベースエラー処理
			xMessage = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
	<font color="red"><strong><%= xMessage %></strong></font>
<p>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
</html>