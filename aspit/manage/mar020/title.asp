<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: title.asp
'*  版数			: 001
'*  機能概要		: ﾀｲﾄﾙ表示
'*  備考			:
'*  更新履歴		: 2003/03/19 Ver 001 版数を001とする  by 幸
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_PURCHASE_STYLESHEET %>">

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
	<img SRC="images/RirekiKanri_Title.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
<tr height="20px">
	<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
		<font color="white">USER</font>
	</td>
	<td bgcolor="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
		<% = Session("LogonID") %>
	</td>
</tr>


</table>

</body>
</html>