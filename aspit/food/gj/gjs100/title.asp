<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/01 Ver 001 版数を001とする  by 白石
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>
<body>

<table border=0 cellspacing=0 cellpadding=0 align="left">
<tr>
	<td nowrap width=175px valign=top>
	<!--タイトル画像-->
	<img SRC="images/syukkadatasouhin_title.gif"  height="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor=<% = REFER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = REFER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width=60px height=12px nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" nowrap bgcolor="<% = REFER_TABLE_FIELD %>" height=12px>
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width=60px height=12px nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height=12px nowrap>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width=60px height=12px nowrap>
		<font color="white">営業所名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height=12px nowrap>
		<% = cfSetSpace(Session("wk_BrcName")) %>
	</td>
</tr>

</table>

</body>
</html>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
