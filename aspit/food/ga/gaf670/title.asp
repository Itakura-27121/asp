<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ダウンロードのタイトル画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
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
			<img name="imgTitle" SRC="images/download_title.gif" HEIGHT="40px"></td></tr>
	</table>


	<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
		BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">USER</font>
		</td>
		<td COLSPAN="3" NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">企業名</font>
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_ComName") %>
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">店舗名</font>
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_BrcName") %>
		</td>
	</tr>
	</table>
</body>
</html>