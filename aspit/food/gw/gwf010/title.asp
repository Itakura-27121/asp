<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@:2001/03/05 Ver 001 ?A???d001?A?・?e  by???I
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
<link rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">

</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP width="175px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/datasoujushinkanri_title.gif"  HEIGHT="40">
	</td>
</tr>
</table>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = DATA_TABLE_BORDERCOLOR %>" bordercolordark="<% = DATA_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = DATA_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = DATA_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = DATA_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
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
