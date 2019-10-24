<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : comment_title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = ORDER_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//-->
</SCRIPT>
</head>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr valign="top">
		<td width="190px">
			<img SRC="../images/hachucommentnyuryoku_title.gif" WIDTH="180" HEIGHT="40">
		</td>
	</tr>
	</table>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">USER</font>
			</td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>">
				<% = Session("LogonID") %>
			</td>
		</tr>
		<tr height="20px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" NOWRAP>
				<font color="white">企業名</font></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
				<% = Session("wk_ComName") %></td>
		</tr>
		<tr height="20px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" NOWRAP>
				<font color="white">店舗名</font></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
				<% = Session("wk_BrcName") %>
			</td>
		</tr>
	</table>

</body>
</html>