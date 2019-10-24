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
'*  更新履歴　　　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*			　　　: 2009/12/8 Rev 9.12.8 カロリー計算の補助機能を付加	by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body>
<table BORDER="0" CELLSPACING="1&quot;" CELLPADDING="1" HEIGHT="45px" style="margin-left:10px;">
<tr>
	<td NOWRAP valign="top">
		<img SRC="images/gmfd60.gif" HEIGHT="40"></td></tr>
</table>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" style="margin-left:10px;">
<tr height="22px">
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap><font color="white">USER</font></td>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Session("LogonID") %></td></tr>
<tr height="22px">
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" NOWRAP><font color="white">企業名</font></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" NOWRAP><% = Session("wk_ComName") %></td></tr>
<tr height="22px">
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">店舗名</font></td>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Session("wk_BrcName") %></td></tr>
</table>
</body>
</html>