<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2000/12/01 Ver 001 ?A???d001?A??E?e  by ?a?J
'*				 : 2001/04/17 Ver 002 METAA?CT?I?E?u?I?X?@by ?N?c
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
<link rel="StyleSheet" type="text/css" href="<% = GC_StyleSheet %>">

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
	<img SRC="images/gcr060.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = GC_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td></tr>
<tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %>
	</td>
</tr>

</table>

</body>
</html>