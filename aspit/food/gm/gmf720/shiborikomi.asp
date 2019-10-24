<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : shiborikomi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'*          　　　: 2012/05/28 Rev 12.5.28 ﾒﾆｭｰCD型・桁数変更対応 by tamura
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>
<!--HTML本文開始-->
<BODY>
<CENTER>
<FORM action="#" method=POST name=frmShiborikomi>
<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
<TD ALIGN="center"><FONT color=white>メニュー絞りこみ条件</FONT></TD>
</TR>
</TABLE>
<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %> align=center>
		<FONT color=white>コード</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
		<INPUT type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 110px" maxlength=14 style="text-align:right">
		～<br>
		<INPUT type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 110px" maxlength=14 style="text-align:right">
		</TD>
	</TR>
	<TR>
		<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %> align=center>
		<FONT color=white>名称</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
		＊<INPUT type="text" name="txtKana" style="HEIGHT: 20px; WIDTH: 140px">＊
		</TD>
	</TR>
</TABLE>
</FORM>
</CENTER>
</BODY>
</HTML>