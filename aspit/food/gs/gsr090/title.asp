<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 002
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2001/04/16 Ver 001 ?A???d001?A?・?e  by ?c??
'*                  : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*                  : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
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
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>食材別仕入表(店舗単位)</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP VALIGN="top">
		<!--タイトル画像-->
			<img SRC="images/syokuzaibetushiirehyo_title.gif" WIDTH="180" HEIGHT="40" ALT="食材別仕入表">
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
		<td NOWRAP BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" HEIGHT="12px">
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
	</tr>
	<tr>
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
