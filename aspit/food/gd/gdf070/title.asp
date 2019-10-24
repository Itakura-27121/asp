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
'*  ファイル名	 : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ダウンロードのタイトル画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/06/20 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<!--タイトル画像-->
	<tr valign="top">
		<td NOWRAP >
			<img name="imgTitle" SRC="images/gdf070.gif" HEIGHT="40px"></td></tr>
	<tr valign="top"><td NOWRAP height="5px"></td></tr>
	<tr valign="top">
		<td NOWRAP >
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" 
		       bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td bgcolor="<% = GD_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">USER</font></td>
			<td NOWRAP bgcolor="<% = GD_TABLE_FIELD %>">
				<% = Session("LogonID") %></td></tr>
		</table>
	</table>
	
</body>
</html>