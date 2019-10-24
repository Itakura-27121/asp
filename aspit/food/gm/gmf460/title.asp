<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/04/25 Ver 001 版数を001とする  by 林田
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

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>

<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/tenpoeigyosyosettei_title.gif" WIDTH="200" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>

</tr>
</table>

</body>
</html>