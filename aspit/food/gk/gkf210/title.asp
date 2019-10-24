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
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr><td NOWRAP width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/gkf210.gif" WIDTH="180" HEIGHT="40"></td></tr>
	</table>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">USER</font></td>
		<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr height="22px">
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="22px">
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
	</table>

</body>
</html>