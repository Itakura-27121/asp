<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/07/24 Ver 001 ?A???d001?A??E?e  by ?c??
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
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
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
	<img src="images/gbf010.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	
<tr>
	<td bgcolor="<% = WORK_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" bgcolor="<% = WORK_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = WORK_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = WORK_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_ComName") %>
	</td>
</tr>
	<tr>

		<td bgcolor="<% = WORK_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = WORK_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
</table>

</body>
</html>