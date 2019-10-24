<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/26 Ver 001 ?A???d001?A?・?e  by ???I
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************,
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="left">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/gyosyasyokuzaimsoushin_title.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_ComName") %>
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
