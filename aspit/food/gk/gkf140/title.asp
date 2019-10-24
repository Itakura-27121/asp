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
'*  更新履歴　　　: 2002/11/27 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>

<body>
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="" HEIGHT="45px">
	<TR>
		<TD NOWRAP width=175px valign=top >
		<!--タイトル画像-->
		<img SRC="images/kaikakesyogo_title.gif" WIDTH="180" HEIGHT="40"></TD></TR>
	</TABLE>
	<TABLE BORDER="1" CELLSPACING="1" CELLPADDING="2" 
						bordercolor=<% = BUYING_TABLE_BORDERCOLOR %> 
						bordercolordark=<% = BUYING_TABLE_BORDERCOLORDARK %> 
						bordercolorlight=<% = BUYING_TABLE_BORDERCOLORLIGHT %>>
	<TR height="20px">
		<TD bgcolor="<% = BUYING_TABLE_TITLE %>" width="60px" NOWRAP>
			<font color="white">USER</font></TD>
		<TD bgcolor="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<% = Session("LogonID") %></TD></TR>
	<TR height="20px">
		<TD bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font></TD>
		<TD colspan="3" NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>">
			<% = Session("wk_ComName") %></TD></TR>
	</TABLE>
</body>

</html>

