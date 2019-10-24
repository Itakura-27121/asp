<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　	: title.asp
'*  版数　　　　	: 001
'*  機能概要　　	: ﾀｲﾄﾙ部表示
'*  備考　　　　	:
'*  更新履歴		: 2006/08/04 Rev 6.8.4 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	 
	<!--タイトル画像-->
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr><td NOWRAP valign="top">
		<img SRC="images/ghf260.gif" WIDTH="227" HEIGHT="40"></td>
<td width="20px"></td>
<td NOWRAP valign="top">
	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
	</table>
		</td></tr>
	</table>

</body>
</html>