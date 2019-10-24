<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  更新履歴　　   : title.asp
'*  版数　　　　　 : 001
'*  機能概要　　　 : タイトル画面を表示
'*  備考　　　　　 :
'*  更新履歴　　　 : 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
 
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px" align="left" WIDTH="240">
	<tr><td NOWRAP valign="top">
		<!--タイトル画像-->
		<img SRC="images/gjs220.gif" WIDTH="227" HEIGHT="40"></td></tr>
	</table>

	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px" NOWRAP><font color="white">USER</font></td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP><% = Session("LogonID") %></td></tr>
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">企業名</font></td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP><% = Session("wk_ComName") %></td></tr>
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" NOWRAP><font color="white">営業所名</font></td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP><% = cfSetSpace(Session("wk_BrcName")) %></td></tr>
	</table>

</body>
</html>