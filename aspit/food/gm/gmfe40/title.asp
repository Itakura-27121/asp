<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
	Call asMain
	
Sub asMain()
	Dim strKoumoku
	
	If  Request("hidComType") = 2 Then
	'仕入先にて
		strKoumoku="営業所名"
	Else
	'企業にて
		strKoumoku="店舗名"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>摘要管理マスタ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table>
	<tr><td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="LEFT">
		<tr>
			<td NOWRAP WIDTH="175px" VALIGN="top">
			<!--タイトル画像-->
				<img SRC="images/gmfe40.gif" WIDTH="170" HEIGHT="40" ALT="摘要管理マスタ">
			</td>
		</tr>
		</table>
	</td></tr>
	<tr><td>
		<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
				<font color="white">USER</font>
			</td>
			<td COLSPAN="3" NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
				<% = Session("LogonID") %>
			</td>
		</tr>
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
				<font color="white">企業名</font>
			</td>
			<td BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
				<% = Session("WK_ComName") %>
			</td>
		</tr>
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="60px" HEIGHT="12px">
				<font color="white"><%=strKoumoku%></font>
			</td>
			<td BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px">
				<% = Session("WK_BrcName") %>
			</td>
		</tr>
		</table>
	<tr><td>
	</table>
</body>
</html>
<%
end sub
%>
