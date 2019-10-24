<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名    : title.asp
'*  版数          : 001
'*  機能概要      : タイトル表示
'*  備考          :
'*  更新履歴      : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
%>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</SCRIPT>

</HEAD>
<BODY>
<!--タイトル画像-->
<TABLE border="0" cellspacing="0" cellpadding="0" height="45px">
	<TR>
		<TD nowrap valign="top"><IMG src="images/gmfg40.gif" height="40"></TD>
	</TR>
</TABLE>
<!--ログイン情報-->
<TABLE border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<TR height="12px">
		<TD bgcolor="<%=MASTER_TABLE_TITLE %>" nowrap width="80px"><FONT color="white">USER</FONT></TD>
		<TD bgcolor="<%=MASTER_TABLE_FIELD %>" nowrap><%=Session("LogonID") %>&nbsp;</TD>
	</TR>
	<TR height="12px">
		<TD bgcolor="<%=MASTER_TABLE_TITLE %>" nowrap><FONT color="white">企業名</FONT></TD>
		<TD bgcolor="<%=MASTER_TABLE_FIELD %>" nowrap><%=Session("wk_ComName") %>&nbsp;</TD>
	</TR>
	<TR height="12px">
		<TD bgcolor="<%=MASTER_TABLE_TITLE %>" nowrap><FONT color="white">店舗名</FONT></TD>
		<TD bgcolor="<%=MASTER_TABLE_FIELD %>" nowrap><%=Session("wk_BrcName") %>&nbsp;</TD>
	</TR>
</TABLE>

</BODY>
</HTML>