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
'*  ファイル名　  : title.asp
'*  版数　　　　　: 002
'*  機能概要　　　: タイトルの表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/17 Ver 001 版数を001とする  by yamamura 
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>

<body>

	<table border="0" cellspacing="0" cellpadding="0">
	<tr height="45px">
		<td nowrap width="175px" valign="top">
		<!--タイトル画像-->
		<img src="images/ghr190.gif" WIDTH="227" HEIGHT="40"></td></tr>
	</table>

	<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<% = Session("wk_ComName") %></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<% = Session("wk_BrcName") %>&nbsp;</td></tr>
	</table>

</body>
</html>