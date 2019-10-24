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
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/04/16 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>

<script language="javascript">
<!--
	history.forward(); 
//-->
</script>


<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/gjr140.gif" HEIGHT="40"></td></tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" bgcolor="<% = REFER_TABLE_FIELD %>" width="150px" NOWRAP>
			<% = Session("LogonID") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" NOWRAP>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" NOWRAP>
			<font color="white">営業所名</font></td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP>
			<% = cfSetSpace(Session("wk_BrcName")) %></td></tr>
	</table>

</body>
</html>