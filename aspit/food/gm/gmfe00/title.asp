<%@ Language=VBScript %> <% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2006/12/26 Rev6.12.27 新規作成 by 安倍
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック作成支援</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="TOP">
		<tr>
			<td NOWRAP WIDTH="175px" VALIGN="top">
				<img SRC="images/gmfe00.gif" WIDTH="200px" HEIGHT="40px" ALT="オーダブック作成支援">
			</td>
		</tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="50px" HEIGHT="12px"><font color="white">USER</font></td>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px"><% = Session("LogonID") %></td>
		</tr>
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="50px" HEIGHT="12px"><font color="white">企業名</font></td>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px"><% = Session("WK_ComName") %></td>
		</tr>
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="50px" HEIGHT="12px"><font color="white">店舗名</font></td>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px"><% = Session("WK_BrcName") %></td>
		</tr>
	</table>
</body>
</html>
