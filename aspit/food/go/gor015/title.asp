<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
%>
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
<link rel="StyleSheet" type="text/css" href="<% = GO_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP WIDTH="175px" VALIGN="top">
		<!--タイトル画像-->
			<img SRC="images/title.gif" WIDTH="170" HEIGHT="40" ALT="請求書発行">
		</td>
	</tr>
	</table>
	
	<table WIDTH="160px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="60px" HEIGHT="12px" BGCOLOR="<% = GO_TABLE_TITLE %>"></colgroup>
	<colgroup HEIGHT="12px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">USER</font>
		</td>
		<td NOWRAP>
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">企業名</font>
		</td>
		<td NOWRAP>
			<% = Session("WK_ComName") %>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">店舗名</font>
		</td>
		<td NOWRAP>
			<% = Session("WK_BrcName") %>
		</td>
	</tr>
	</table>
	
</body>
</html>
