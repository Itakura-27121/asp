<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/04/08 Ver 001 版数を001とする  by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	Call csGetCookie
%>
<BODY>
	<TABLE border="0" cellspacing="0" cellpadding="0" height="45px">
	<TR><TD nowrap valign="top">
		<!--タイトル画像-->
		<IMG src="images/gjr230.gif" height="40"></TD></TR>
	</TABLE>

	<!--ログイン情報-->
	<TABLE border="1" cellspacing="1" cellpadding="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<TR height="22px">
		<TD bgcolor="<% = REFER_TABLE_TITLE %>" nowrap width="80px"><FONT color="white">USER</FONT></TD>
		<TD bgcolor="<% = REFER_TABLE_FIELD %>" nowrap><% = Session("LogonID") %></TD>
	</TR>
	<TR height="22px">
		<TD bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><FONT color="white">企業名</FONT></TD>
		<TD bgcolor="<% = REFER_TABLE_FIELD %>" nowrap><% = Session("wk_ComName") %></TD>
	</TR>
	<TR height="22px">
		<TD bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><FONT color="white">営業所名</FONT></TD>
		<TD bgcolor="<% = REFER_TABLE_FIELD %>" nowrap><% = cfSetSpace(Session("wk_BrcName")) %></TD>
	</TR>
	</TABLE>
</BODY>
</HTML>

