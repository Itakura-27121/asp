<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : ginkomdata_none.asp
'*  版数　　　　　: 001
'*  機能概要　　　: MANAGE_オブジェクト無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/04 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>該当データなし</title>
</head>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
<td nowrap align="center">
<center><font color="red" size="4"><%=Request("xMsg")%></font>
<p>
	<form action="../../menu/default.asp" method="POST" name="frmMenu" target="_self" >
	<input type="submit" value="ﾒﾆｭｰへ戻る" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
	</form>
</center>
</td></tr></table>
</body>
</html>