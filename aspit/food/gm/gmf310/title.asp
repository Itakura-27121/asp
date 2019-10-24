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
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/19 Ver 001 版数を001とする  by 林田
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr><td NOWRAP width="175px" valign="top">
		<img SRC="images/recipem_title.gif" WIDTH="170" HEIGHT="40"></td></tr>
	</table>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" 
				bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
				bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap><font color="white">USER</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" ><% = Session("LogonID") %></td></tr>
	<tr height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" NOWRAP><font color="white">企業名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" NOWRAP><% = Session("wk_ComName") %></td></tr>
	<tr height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">店舗名</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" ><% = Session("wk_BrcName") %></td></tr>
	</table>

</body>
</html>