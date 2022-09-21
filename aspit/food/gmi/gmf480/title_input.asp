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
'*  ファイル名　  : title_input.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/09 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</SCRIPT>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<tr>
		<td NOWRAP width="175px" valign="top">
		<!--タイトル画像-->
			<img SRC="images/kigyosyokuzaim_title.gif" WIDTH="170" HEIGHT="40">
		</td>
	</tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>

	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_ComName") %>
		</td>

	</tr>
	</table>
</body>
</html>