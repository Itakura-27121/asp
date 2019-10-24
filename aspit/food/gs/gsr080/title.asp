<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 002
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2001/03/23 Ver 001 ?A???d001?A??E?e  by ?c??
'*                  : 2001/04/17 Ver 002 METAA?CT?I?E?u?I?X?@by ?N?c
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
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<body>
	<table border="0" cellspacing="0" cellpadding="0" height="45px">
	<tr>
		<td nowrap width="175px" valign="top">
		<!--タイトル画像-->
		<img src="images/shiiresakibetushiirejunihyo_title.gif" WIDTH="180" HEIGHT="40">
		</td>
	</tr>
	</table>
	
	<table border="1" cellspacing="1" cellpadding="2"
	 bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = PURCHASE_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="45px" height="12px" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = PURCHASE_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_BrcName") %>
		</td>
	</tr>
	</table>
</body>
</html>

