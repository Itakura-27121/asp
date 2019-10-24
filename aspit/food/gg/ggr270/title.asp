<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトルを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/03 Ver 001 版数を001とする  by toho大森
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	call csGetCookie
%>
</head>

<body>
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/ggr270.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	<tr>

		<td bgcolor="<% = GG_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %></td>
	</tr>
</table>

<form name="frmList" target="fraList" action="list.asp" method="post">
	<input type="hidden" name="selKensu">
</form>		

</body>
</html>