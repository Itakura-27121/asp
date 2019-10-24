<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2003/05/09 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
Dim xMsg

select case Request("errorCd")
case 1
	xMsg = "企業マスタより決算月・決算日を取得できませんでした"
case 2
	xMsg = "店舗マスタに必要なデータが存在しませんでした"
case 3
	xMsg = "業態マスタに必要なデータが存在しませんでした"
case 4
	xMsg = "地区マスタに必要なデータが存在しませんでした"
case 5
	xMsg = "時間帯マスタ(売上基本マスタ)に必要なデータが存在しませんでした"
case 6
	xMsg = "売上基本マスタに必要なデータが存在しませんでした"
case else
	xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
end select
%>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%= xMsg %></strong></font>
		<p>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1></form></td></tr>
	</table>
</body>
</html>