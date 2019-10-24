<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : bottom.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 処理ボタンを表示
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../portal/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../vbscript.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_SUBWIN_STYLESHEET %>">
</HEAD>

<BODY>
<TABLE width="100%">
<TR>
	<TD align="left">
		<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" id="button1" name="btnSerch" onclick="parent.fraHed.afOnclickSubmit();">
		<INPUT type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="button1" name="btnReset" onclick="parent.fraHed.document.frmSearch.reset();">
	</TD>
	<TD align="right">
		<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()">
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>