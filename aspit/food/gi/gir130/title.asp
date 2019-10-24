<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/02/05 Ver 001 版数を001とする  by にしむら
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
<link rel="StyleSheet" type="text/css" href="<% =  GI_STYLESHEET %>">
</head>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="images/gir130.gif" WIDTH="227" HEIGHT="40">
		</td>
	</tr>
	<tr>
		<td>
			<!--ログイン情報-->
			<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = GI_TABLE_TITLE %>" width="60px" height="12px" nowrap>
					<font color="white">USER</font>
				</td>
				<td colspan="3" NOWRAP bgcolor="<% = GI_TABLE_FIELD %>" height="12px">
					<% = Session("LogonID") %>
				</td>
			</tr>

			<tr>
				<td bgcolor="<% = GI_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
					<font color="white">企業名</font>
				</td>
				<td bgcolor="<% = GI_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_ComName") %>
				</td>
			</tr>

			<tr>
				<td bgcolor="<% = GI_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
					<font color="white">店舗名</font>
				</td>
				<td bgcolor="<% = GI_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_BrcName") %>
				</td>
			</tr>

			</table>
		</td>
	</tr>
</table>
</body>
</html>
