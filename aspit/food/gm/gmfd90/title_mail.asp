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
'*  ファイル名　  : title_mail.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注ｺﾒﾝﾄﾒｰﾙ受信設定タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.6 新規作成  by tamura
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
		<img SRC="images/gmfd90_mail.gif" width="200px" height="40px"></td></tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">USER</font>
		</td>
		<td COLSPAN="3" NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("LogonID") %>&nbsp;
		</td>
	</tr>
	<tr>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">企業名</font>
		</td>
		<td BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_ComName") %>&nbsp;
		</td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
			<font color="white">営業所名</font>
		</td>
		<td BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
			<% = Session("WK_BrcName") %>&nbsp;
		</td>
	</tr>
	</table>
</body>
</html>
