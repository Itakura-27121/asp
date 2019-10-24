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
'*  ファイル名　　: title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトルを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/09 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	<table border="0" cellspacing="0" cellpadding="0" height="45px">
	<tr>
		<td nowrap width="175px" valign="top">
		<!--タイトル画像-->
		<img src="images/ggf280.gif" HEIGHT="40"></td></tr>
	</table>

	<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">USER</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" nowrap><% = Session("LogonID") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" nowrap><% = Session("wk_ComName") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = GG_TABLE_TITLE %>" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
	</table>
	
</body>
</html>