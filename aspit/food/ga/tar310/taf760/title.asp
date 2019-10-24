<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2008/10/30 Ver 8.10.30 ?V?K?i?Ê by ?k?L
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
<link rel="StyleSheet" type="text/css" href="<% =SELL_STYLESHEET %>">

</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP width="175px" valign="top">
	<!--ƒ^ƒCƒgƒ‹‰æ‘œ-->
	<img SRC="images/taf760.gif" WIDTH="200" HEIGHT="40">
	</td>
</tr>
</table>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_SUBFIELD %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = SELL_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID")%>
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_SUBFIELD %>" width="60px" height="12px" NOWRAP>
		<font color="white">Šé‹Æ–¼</font>
	</td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_SUBFIELD %>" width="45px" height="12px" NOWRAP>
		<font color="white">“X•Ü–¼</font>
	</td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %>
	</td>
</tr>


</table>

</body>
</html>