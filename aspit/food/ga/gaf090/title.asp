<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/10 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</head>
<body>

<table border="0" cellspacing="0" cellpadding="0" align="left">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/masterdatadownload_title.gif" WIDTH="200" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" nowrap>
		<% = cfSetSpace(Session("wk_BrcName")) %>
	</td>
</tr>

</table>

</body>
</html>
<script Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</script>
