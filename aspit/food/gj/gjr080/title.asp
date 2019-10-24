<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  更新履歴　　   : title.asp
'*  版数　　　　　 : 002
'*  機能概要　　　 : ?^?C?g???a?E?d?\?|
'*  備考　　　　　 :
'*  更新履歴　　　 : 2000/12/01 Ver 001 版数を001とする  by ?a?J
'*				   : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*				   : 2006/05/30 Ver 003 HTML整理　by 山村
'*				   : 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
 
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr><td NOWRAP valign="top">
		<!--タイトル画像-->
		<img SRC="images/nouhinmeisaisyo_title.gif" WIDTH="180" HEIGHT="40"></td></tr>
	</table>

	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px" NOWRAP><font color="white">USER</font></td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP><% = Session("LogonID") %></td></tr>
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">企業名</font></td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP><% = Session("wk_ComName") %></td></tr>
	<tr height="22px">
<%	If Cint(Right(Trim(SESSION("PROCID")),1)) = 0 Then%>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" NOWRAP><font color="white">営業所名</font></td>
<%	Else%>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" NOWRAP><font color="white">店舗名</font></td>
<%	End If%>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP><% = cfSetSpace(Session("wk_BrcName")) %></td></tr>
	</table>

</body>
</html>