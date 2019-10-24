<%@ Language=VBScript %>
<% Option Explicit %>
<% 
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ログイン情報表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP valign="top">
		<!--タイトル画像-->
		<img SRC="images/ggf340.gif" WIDTH="200" HEIGHT="40">
		</td>
	</tr>
	</table>
	<table border="1" cellspacing="1" cellpadding="2" 
		   bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		   bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
	       bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px" >
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px"nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr height="22px" >
		<td bgcolor="<% = GG_TABLE_TITLE %>"nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="22px" >
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
			<% = Session("wk_BrcName") %></td></tr>
	</table>

</body>

</html>
<script Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</script>
