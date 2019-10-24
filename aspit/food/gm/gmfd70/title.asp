<%@ Language=VBScript %>
<% Option Explicit %>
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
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
		<td NOWRAP VALIGN="top">
		<!--タイトル画像-->
			<img SRC="images/gmfd70.gif" WIDTH="200" HEIGHT="40" ALT="店舗実施メニュー選択マスタ">
		</td>
	</tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">USER</font>
		</td>
		<td COLSPAN="3" NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" WIDTH="100px" HEIGHT="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">企業名</font>
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_ComName") %>
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="45px" HEIGHT="12px">
			<font color="white">店舗名</font>
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_BrcName") %>
		</td>
	</tr>
	</table>
	
</body>
</html>
