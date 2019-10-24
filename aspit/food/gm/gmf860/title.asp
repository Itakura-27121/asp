<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を作成
'*  備考　　　　　:
'*  更新日付		 : 2002/04/02 Ver 001 版数を001とする  by 宮城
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<%
	call csGetCookie
%>
<body>
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap valign="top">
		<!--タイトル画像-->
		<img SRC="images/gmf860.gif" height="40">
		</td>
	</tr>
	<tr><td>
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
				<font color="white">USER</font></td>
			<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="100px">
				<% = Session("LogonID") %></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
				<font color="white">企業名</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
				<% = Session("wk_ComName") %>
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
				<% = Session("wk_BrcName") %>&nbsp;
			</td></tr>
		</tr>
		</table>
	</td></tr>
	</table>
</body>
</html>