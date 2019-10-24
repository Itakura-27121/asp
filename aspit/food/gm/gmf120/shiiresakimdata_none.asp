<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : shiiresakimdata_none.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_仕入先無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/08 Ver 001 版数を001とする  by 田中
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>該当データなし</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>

<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
<td nowrap align="center">
<center><font color="red" size="4"><%=Request("xMsg")%></font>
<p>
<form action="<%=Application("Food_To_Portal")%>" method="post" id="form1" name="frmLogin">
<input type="submit" value="ログイン画面へ" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
</form>
</center>
</td></tr></table>
</body>
</html>