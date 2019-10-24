<%@ Language=VBScript %><% Option Explicit %>
<%
'*************************************************************************
'*  ファイル名　　	: title.asp
'*  版数			: 001
'*  機能概要		: タイトルフレーム表示
'*  備考			:
'*  更新履歴　　	: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'*  　　　　		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'*************************************************************************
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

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
	<img SRC="images/tar740.gif" WIDTH="200" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = SELL_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td></tr>
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font></td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %></td></tr>
</table>

</body>
</html>