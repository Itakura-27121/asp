<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/13 Ver 001 ?A???d001?A?・?e  by ?c??
'*				 : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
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
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">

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
	<img src="images/shiharaiyoteisyokai_title.gif" width="170px" height="40px">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = BUYING_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" nowrap bgcolor="<% = BUYING_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = BUYING_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = BUYING_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_ComName") %>
	</td>
	<td bgcolor="<% = BUYING_TABLE_TITLE %>" width="45px" height="12px" nowrap>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = BUYING_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_BrcName") %>
	</td>
</tr>
</table>

</body>
</html>