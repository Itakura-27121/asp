<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示（FCジー）
'*  備考            :
'*  更新履歴        : 2002/11/29 Ver 001 版数を001とする  by 山村
'*                  : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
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
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<title>買掛明細照合</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" Width="100%" HEIGHT="45px">
	<tr>
		<td NOWRAP valign="top" width="175px">
			<!--タイトル画像-->
			<img SRC="images/kaikakemeisaisyogo_title.gif" WIDTH="180px" HEIGHT="40px">
		</td>
	</tr>
	</table>
	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">USER</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	</table>
</body>
</html>

