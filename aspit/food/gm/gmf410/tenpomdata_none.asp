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
'*  ファイル名　  : tenpomdata_none.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_店舗無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/03/09 Ver 001 版数を001とする  by 田中
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>該当データなし</title>
</head>

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>

<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
<td nowrap align="center">
<center><font color="red"><% = Request("xMsg") %></font>
<p>
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
</html>