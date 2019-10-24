<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: title.asp
'*  機能概要	: タイトル画面表示
'*  備考		:
'*  更新履歴	: 2001/01/23 Ver 001 版数を001とする  by?R?{
'*				: 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*				: Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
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
	<!--タイトル画像-->
	<img SRC="images/juchusyokai_tenpo_title.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<%
'仕入先ログイン時のみ表示、企業ログイン時非表示
If SESSION("PROCID") = P_CON_PROGRAM_ID_SHIIRE Then
%>
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">営業所名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = cfSetSpace(Session("wk_BrcName")) %>
	</td>
</tr>
<%
End If
%>
</table>
</body>
</html>