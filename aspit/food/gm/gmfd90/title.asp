<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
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
<title>取引設定マスタ</title>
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
		<td NOWRAP WIDTH="175px" VALIGN="top">
		<!--タイトル画像-->
			<img SRC="images/gmfd90.gif" WIDTH="170" HEIGHT="40" ALT="取引設定マスタ">
		</td>
	</tr>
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
			<% = Session("LogonID") %>&nbsp;
		</td>
	</tr>
	<tr>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">企業名</font>
		</td>
		<td BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_ComName") %>&nbsp;
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">営業所名</font>
		</td>
		<td BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_BrcName") %>&nbsp;
		</td>
	</tr>
	</table>
	
</body>
</html>
