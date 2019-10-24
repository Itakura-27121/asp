<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ???u?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/10/18 Ver 001 ?A???d001?A??E?e  by ?u?!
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
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
var KakuninFlg = false;		//確認用フラグ(明細フレーム)
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body>

<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px" width="100%">
<tr>
	<td NOWRAP width="180px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/gcf020.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr><tr>
<td valign="top">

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
	<td bgcolor="<% = GC_TABLE_TITLE %>" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
	<tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" height="12px" NOWRAP>
		<font color="white">店舗名</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %></td></tr>
</tr>
</table>
</td></tr>
</table>
</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</html>