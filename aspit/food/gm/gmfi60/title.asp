<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　	: title.asp
'*  版数　　　　	: 001
'*  機能概要　　	: ﾀｲﾄﾙ部表示
'*  備考　　　　	:
'*  更新履歴		: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP valign="top">
		<!--タイトル画像-->
		<img SRC="images/gmfi60.gif" WIDTH="170" HEIGHT="40">
		</td>
	</tr>
	</table>

	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>

	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %>
		</td>
	</tr>
	</table>

</body>
</html>
