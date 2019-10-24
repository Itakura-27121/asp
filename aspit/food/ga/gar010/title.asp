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
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/08/02 Ver 001 ?A???d001?A?・?e  by ?c??
'*　　　　　　　　: 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="JavaScript">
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
	<img src="images/uriagenippou_title.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" nowrap>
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
		<% = Session("wk_BrcName") %>&nbsp;</td>
</tr>
</table>

</body>
</html>