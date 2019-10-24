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
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2006/09/27 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>食材別仕入表(仕入先単位)</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP VALIGN="top">
		<!--タイトル画像-->
			<img SRC="images/gsr190.gif" WIDTH="180" HEIGHT="40">
		</td>
	</tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" WIDTH="60px">
			<font color="white">USER</font></td>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" >
			<% = Session("LogonID") %></td></tr>
	<tr height="20px">
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" >
			<font color="white">企業名</font></td>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" >
			<% = Session("WK_ComName") %></td></tr>
	<tr height="20px">
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" >
			<font color="white">店舗名</font></td>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" >
			<% = Session("WK_BrcName") %></td></tr>
	</table>
	
</body>
</html>
