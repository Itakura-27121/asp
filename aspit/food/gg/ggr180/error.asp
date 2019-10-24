<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 該当データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>

<html>
<head>
</head>

<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
	<%
	select case Request("errorCd")
	Case "0"
		%>
		<font color="red"><strong>企業マスタより決算月・決算日を取得できませんでした<br></strong></font>
		<%
	Case "1"
		%>
		<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	Case "2"
		%>
		<font color="red"><strong>部門マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	Case "3"
		%>
		<font color="red"><strong>在庫基本マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	Case SQL_DATA_NONE
		%>
		<font color="red"><strong>検索データがありませんでした<br></strong></font>
		<%
	Case SQL_NG
		%>
		<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		<%
	Case Else
		%>
		<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		<%
	end select
	%>
	<p>
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1"></form>
	</td></tr></table>
	</center>
</body>
</html>

