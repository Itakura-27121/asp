<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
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
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	call csGetCookie
%>
<BODY>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 ALIGN="left">
	<TR>
		<TD NOWRAP width=200px valign=top>
		<!--タイトル画像-->
		<img SRC="images/gmff80.gif" HEIGHT="40">
		</TD>
	</TR>
	</TABLE>

	<TABLE BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
			<FONT color="white">USER</FONT>
		</TD>
		<TD colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px>
			<% = Session("LogonID") %>
		</TD>
	</TR>
	<TR>
		<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px NOWRAP>
			<FONT color="white">企業名</FONT>
		</TD>
		<TD bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px NOWRAP>
			<% = Session("wk_ComName") %>
		</TD>
		<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<FONT color="white">営業所名</FONT>
		</TD>
		<TD bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_BrcName") %>&nbsp;
		</TD>
	</TR>

	</TABLE>

</BODY>
</HTML>