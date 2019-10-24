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
'*  ファイル名	　　: title.asp
'*  版数			: 001
'*  機能概要		: タイトル表示
'*  備考			:
'*  更新履歴　　　　: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/gdf110.gif" WIDTH="180" HEIGHT="40"></td></tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = GD_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" NOWRAP bgcolor="<% = GD_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %></td></tr>
	</table>

</body>
</html>