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
'*	ファイル名	: title.asp
'*  版数			: 001
'*  機能概要		: ﾀｲﾄﾙ表示
'*  備考			:
'*  更新履歴		: 2003/03/31 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	call csGetCookie
%>
<body>
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/gzf030.gif" WIDTH="227" HEIGHT="40">
		</td>
	</tr>
	<tr>
		<td>
			<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="60px" height="12px" nowrap>
					<font color="white">USER</font></td>
				<td colspan="3" nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" height="12px" width="100px">
					<% = Session("LogonID") %></td></tr>
			</table>
		</td>
	</tr>
	</table>

</body>
</html>