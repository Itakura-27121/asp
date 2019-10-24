<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/ Ver 001 版数を001とする  by 姫原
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");

}
-->
</script>

<%
	call csGetCookie
%>
<body onload="asSetKensu();">
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0>
	<TR>
		<TD NOWRAP width=200px valign=top>
		<!--タイトル画像-->
		<img SRC="images/gff120.gif" WIDTH="200" HEIGHT="40">
		</TD>
	</TR>
	</TABLE>

	<TABLE BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = GF_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = GF_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GF_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD bgcolor="<% = GF_TABLE_TITLE %>" width=60px height=12px nowrap>
			<font color="white">USER</font>
		</TD>
		<TD colspan="3" NOWRAP bgcolor="<% = GF_TABLE_FIELD %>" width=150px height=12px nowrap>
			<% = Session("LogonID") %>
		</TD>
	</TR>

	<TR>
		<TD bgcolor="<% = GF_TABLE_TITLE %>" width=60px height=12px NOWRAP>
			<font color="white">企業名</font>
		</TD>
		<TD bgcolor="<% = GF_TABLE_FIELD %>" height=12px NOWRAP>
			<% = Session("wk_ComName") %>
		</TD>

	</TR>
<tr>

	<td bgcolor="<% = GF_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font></td>
	<td bgcolor="<% = GF_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %></td></tr>

	</TABLE>

</body>
</html>