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
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<!--タイトル画像-->
	<tr valign="top">
		<td NOWRAP>
			<img name="imgTitle" SRC="images/gif290.gif" WIDTH="227" HEIGHT="40"></td></tr>
	</table>


	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = GI_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = GI_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="23px">
		<td NOWRAP BGCOLOR="<% = GI_TABLE_TITLE %>" WIDTH="60px">
			<font color="white">USER</font></td>
		<td COLSPAN="3" NOWRAP BGCOLOR="<% = GI_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr HEIGHT="23px">
		<td NOWRAP BGCOLOR="<% = GI_TABLE_TITLE %>">
			<font color="white">企業名</font></td>
		<td NOWRAP BGCOLOR="<% = GI_TABLE_FIELD %>">
			<% = Session("WK_ComName") %></td>
		<td NOWRAP BGCOLOR="<% = GI_TABLE_TITLE %>" WIDTH="60px">
			<font color="white">店舗名</font></td>
		<td NOWRAP BGCOLOR="<% = GI_TABLE_FIELD %>">
			<% = Session("WK_BrcName") %></td></tr>
	</table>
	
</body>
</html>