<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/01/17 Ver 001 版数を001とする  by toho大森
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
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">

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
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/gdr100.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
<tr height="22px">
	<td bgcolor="<% = GD_TABLE_TITLE %>" width="80px" NOWRAP><font color="white">USER</font></td>
	<td bgcolor="<% = GD_TABLE_FIELD %>" NOWRAP><% = Session("LogonID") %></td></tr>
<tr height="22px">
	<td bgcolor="<% = GD_TABLE_TITLE %>" nowrap><font color="white">企業名</font></td>
	<td bgcolor="<% = GD_TABLE_FIELD %>" NOWRAP><% = Session("wk_ComName") %></td></tr>
<%select case CStr(Session("wk_ComType"))%>
<%case "2"%>
	<tr height="22px">
		<td bgcolor="<% = GD_TABLE_TITLE %>" NOWRAP><font color="white">営業所名</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" NOWRAP><% = cfSetSpace(Session("wk_BrcName")) %></td></tr>
<%case "3","4"%>
	<tr height="22px">
		<td bgcolor="<% = GD_TABLE_TITLE %>" NOWRAP><font color="white">店舗名</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" NOWRAP><% = cfSetSpace(Session("wk_BrcName")) %></td></tr>
<%end select%>
</table>
</body>
</html>