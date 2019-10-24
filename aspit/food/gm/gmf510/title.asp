<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	 : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ダウンロードのタイトル画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/10 Ver 001 版数を001とする  by 山村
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
		<td NOWRAP width="175px">
			<img name="imgTitle" SRC="images/download_title.gif" WIDTH="170px" HEIGHT="40px"></td></tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">USER</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" NOWRAP>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
	</table>
	
</body>
</html>