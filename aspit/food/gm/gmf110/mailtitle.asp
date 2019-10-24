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
'*  ファイル名　  : mailtitle.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/12/26 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>

<body >
	<!--タイトル画像-->
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap valign="top">
		<img SRC="images/gmf110_2.gif" width="200px" height="40px"></td></tr>
	</table>

	<table border="1" cellspacing="1" cellpadding="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="23px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="23px" width="100px">
			<% = Session("LogonID") %></td></tr>

	</table>

</body>
</html>
