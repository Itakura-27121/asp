<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : shiborikomi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/04/20 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2005/02/16 Ver 002 機能追加(選択)  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<!--HTML本文開始-->
<BODY>
	<FORM action="#" method=POST name=frmShiborikomi>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR bgcolor=<% = MASTER_TABLE_TITLE %> height="20px">
		<TD ALIGN="center" colspan="2"><FONT color="white">仕入先絞りこみ条件</FONT></TD></TR>
	<TR height="20px">
		<TD WIDTH="40px" bgcolor=<% = MASTER_TABLE_TITLE %> align="center"><FONT color="white">コード</FONT></TD>
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>　
			<INPUT type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right">
			～
			<INPUT type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right"></TD></TR>
	<TR height="20px">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> align="center"><FONT color="white">略称</FONT></TD>
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
			＊<INPUT type="text" name="txtKana" maxlength="30" style="HEIGHT: 20px; WIDTH: 160px">＊</TD></TR>
	<TR height="20px">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> align="center"><FONT color="white">選択</FONT></TD>
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type="hidden" name="hidSentaku" value="0">
			<INPUT type="radio" name="radSentaku" value="0" checked onclick="frmShiborikomi.hidSentaku.value=this.value">全て
			<INPUT type="radio" name="radSentaku" value="1" onclick="frmShiborikomi.hidSentaku.value=this.value">選択分
			<INPUT type="radio" name="radSentaku" value="2" onclick="frmShiborikomi.hidSentaku.value=this.value">未選択分	</TD></TR>
	</TABLE>
	</FORM>
</BODY>
</HTML>