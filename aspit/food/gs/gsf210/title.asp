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
'*  ファイル名      : title.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2010/06/11 Rev 10.6.11 新規登録 by oisi
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>未検品伝票ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="LEFT">
	<tr>
		<td NOWRAP WIDTH="230px" VALIGN="top">
		<!--タイトル画像-->
			<img SRC="images/GSF210.gif" WIDTH="227" HEIGHT="40" ALT="未検品伝票ダウンロード">
		</td>
	</tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">USER</font>
		</td>
		<td COLSPAN="3" NOWRAP BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">企業名</font>
		</td>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_ComName") %>
		</td>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">店舗名</font>
		</td>
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_BrcName") %>
		</td>
	</tr>
	</table>
	
</body>
</html>
