<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : shiborikomi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<!--HTML本文開始-->
<body>
	<form action="shiborikomi.asp#" method="POST" name="frmShiborikomi">
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px">
		<td ALIGN="center" colspan="2"><font color="white">関連仕入先絞りこみ条件</font></td></tr>
	<tr height="20px">
		<td WIDTH="40px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">コード</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">　
			<input type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right"></td></tr>
	<tr height="20px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">略称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtKana" maxlength="30" style="HEIGHT: 20px; WIDTH: 160px">＊</td></tr>
	<tr height="20px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">選択</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hidSentaku" value="0">
			<input type="radio" name="radSentaku" value="0" checked onclick="frmShiborikomi.hidSentaku.value=this.value">全て
			<input type="radio" name="radSentaku" value="1" onclick="frmShiborikomi.hidSentaku.value=this.value">選択分
			<input type="radio" name="radSentaku" value="2" onclick="frmShiborikomi.hidSentaku.value=this.value">未選択分</td></tr>
	</table>
	</form>
</body>
</html>