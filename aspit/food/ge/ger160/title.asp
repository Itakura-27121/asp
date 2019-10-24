<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2007/12/05 Rev7.12.10 新規作成 by 安倍 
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
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
</head>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="images/ger160.gif" WIDTH="180" HEIGHT="40">
		</td>
	</tr>
	<tr>
		<td>
			<!--ログイン情報-->
			<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = GE_TABLE_TITLE %>" width="60px" height="12px" nowrap>
					<font color="white">USER</font>
				</td>
				<td colspan="3" NOWRAP bgcolor="<% = GE_TABLE_FIELD %>" height="12px">
					<% = Session("LogonID") %>
				</td>
			</tr>

			<tr>
				<td bgcolor="<% = GE_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
					<font color="white">企業名</font>
				</td>
				<td bgcolor="<% = GE_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_ComName") %>
				</td>
			</tr>

			<tr>
				<td bgcolor="<% = GE_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
					<font color="white">店舗名</font>
				</td>
				<td bgcolor="<% = GE_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_BrcName") %>
				</td>
			</tr>

			</table>
		</td>
	</tr>
</table>
</body>
</html>
