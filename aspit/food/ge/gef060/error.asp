<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 該当データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>

<html>
<head>
<title>該当データなしまたはDBエラー</title>
</head>

<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
	<%
	select case Request("errorCd")
	case "0"
		%>
		<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "1"
		%>
		<font color="red"><strong>部署マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "2"
		%>
		<font color="red"><strong>単価関連のマスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "3"
		%>
		<font color="red"><strong>勤怠基本マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "99"
	'DBエラー処理
		%>
		<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>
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

