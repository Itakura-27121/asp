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
'*  ?X?V???d?@?@?@: 2001/08/08 Ver 001 ?A???d001?A??E?e  by ?a?J
'*  更新履歴　　　: 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/gfr070.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>
 
<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = GF_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = GF_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = GF_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = GF_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<tr>

	<td bgcolor="<% = GF_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = GF_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %>&nbsp;
	</td>
</tr>
</table>
</body>
</html>
