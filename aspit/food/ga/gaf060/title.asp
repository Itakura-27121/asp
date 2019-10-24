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
'*  備考　　　　　: gaf090と統合
'*  更新履歴　　　: 2006/04/13 Rev 6.4.13 新規作成 by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</head>

<body>

	<table border="1" cellspacing="1" cellpadding="2" 
		   bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" 
		   bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" 
	       bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px" >
		<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px"nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr height="22px" >
		<td bgcolor="<% = SELL_TABLE_TITLE %>"nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="22px" >
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<% = Session("wk_BrcName") %></td></tr>
	</table>

</body>

</html>
<script Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</script>
