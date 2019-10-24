<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: title.asp
'*  版数			: 001
'*  機能概要		: タイトル画面の表示
'*  備考			:
'*  更新履歴		: 2002/09/05 Ver 001 版数を001とする  by 柴田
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP width="175px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/ghf120.gif" WIDTH="200" HEIGHT="40">
	</td>
</tr>
</table>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
</tr>
</table>

</body>
</html>