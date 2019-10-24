<%@ Language=VBScript %><% Option Explicit %>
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
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/01 Rev6.8.9 新規作成 by 安倍
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<script language="JavaScript">
<!--//
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<body>
	<table border="0" cellspacing="1" cellpadding="1" align="left" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr><td nowrap width="175px" valign="top">
			<!--タイトル画像-->
			<img src="images/ghf250.gif" WIDTH="180" HEIGHT="40">
		</td></tr>
	</table>
	<table border="1" cellspacing="1" cellpadding="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %>
		</td>
		</tr>
		<tr>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
				<font color="white">企業名</font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" nowrap>
				<% = Session("wk_ComName") %>
			</td>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="45px" height="12px" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" nowrap>
				<% = Session("wk_BrcName") %>
			</td>
		</tr>
	</table>
</body>
</html>

