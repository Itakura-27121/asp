<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  更新履歴　　   : title.asp
'*  版数　　　　　 : 001
'*  機能概要　　　 : タイトル画面を表示
'*  備考　　　　　 :
'*  更新履歴　　　 : 2006/01/26 Rev 6.1.28 新規作成 by Abe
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
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>
<body>
 
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/nouhinmeisaisyo_title.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px" height="12px" NOWRAP>
		<font color="white">USER</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" width="250px" NOWRAP>
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" width="250px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px" height="12px" NOWRAP>
		<font color="white">営業所名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" width="250px" NOWRAP>
		<% = cfSetSpace(Session("wk_BrcName")) %>
	</td>
</tr>

</table>

</body>
</html>
