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
'*  ファイル名	: title.asp
'*  版数		: 001
'*  機能概要	: タイトル画面を表示
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	Call csGetCookie
%>
<body>
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap valign="top">
		<!--タイトル画像-->
		<img src="images/gjr180.gif" height="40">
	</td>
</tr>
</table>
<!--ログイン情報-->
<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
<tr height="22px">
	<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap width="80px">
		<font color="white">USER</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
		<% = Session("LogonID") %>
	</td>
</tr>
<tr height="22px">
	<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<tr height="22px">
	<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
		<font color="white">営業所名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
		<% = cfSetSpace(Session("wk_BrcName")) %>
	</td>
</tr>
</table>
</body>
</html>

