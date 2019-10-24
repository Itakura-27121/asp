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
'*  ファイル名　	: title.asp
'*  版数　　　　	: 001
'*  機能概要　　	: ﾀｲﾄﾙ部表示
'*  備考　　　　	:
'*  更新履歴　　	: 2007/11/28 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">
<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>

	<table border="0" cellspacing="0" cellpadding="0">
	<tr height="45px" valign="top">
		<td nowrap width="175px">
		<!--タイトル画像-->
			<img src="images/gwr160.gif" WIDTH="170px" HEIGHT="40px"></td></tr>
	</table>

	<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = DATA_TABLE_BORDERCOLOR %>" bordercolordark="<% = DATA_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = DATA_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
		<td bgcolor="<% = DATA_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" bgcolor="<% = DATA_TABLE_FIELD %>" nowrap>
			<% = Session("LogonID") %></td></tr>
	<tr height="23px">
		<td bgcolor="<% = DATA_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = DATA_TABLE_FIELD %>" nowrap>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="23px">
		<td bgcolor="<% = DATA_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = DATA_TABLE_FIELD %>" nowrap>
			<% = Session("wk_BrcName") %></td></tr>
	</table>

</body>
</html>