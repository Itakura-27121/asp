<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : data_none.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 仕入先・企業マスタ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
	<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
		<title>該当データなしまたはDBエラー</title>
	</head>

	<SCRIPT Language="JavaScript">
		<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
		-->
	</SCRIPT>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
	<center><font color="red" size="4"><%=Request("xMsg")%></font>
	<p>
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="post" id="form1" name="form1">
		<input type="submit" value="メニュー画面へ" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
		</form>
	</center>
	</td></tr></table>
</body>
</html>
