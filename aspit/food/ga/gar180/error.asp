<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2001/10/11 Ver 001 版数を001とする  by 中本
'*				  : 2010/02/12 Ver 002 SVR対応 by 鈴木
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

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
<%
Select Case Request("errorCd")
Case 1
	%>
	<font color="red"><strong>企業マスタより決算月・決算日を取得できませんでした<br></strong></font>
	<%
Case 2
	%>
	<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
Case 3
	%>
	<font color="red"><strong>表示可能な店舗が存在しませんでした<br></strong></font>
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
End Select
%>
<p>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<input type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
</html>