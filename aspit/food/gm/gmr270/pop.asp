<%@ Language=VBScript %>
<% Option Explicit %>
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>注意事項/項目説明</title>
</head>

<body>

	<center>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td nowrap align="center" colspan="3"><font color="white">条件表示</font></td></tr>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left" rowspan="5"><font color="white">初期選択</font></td>
		<td width="60px" nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">表示件数</td>
		<td width="440px" nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="5">Cookieを使用して前回検索押下時の条件を保持しています</td></tr>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_FIELD %>"> 
		<td nowrap align="left">検索条件</td>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_FIELD %>"> 
		<td nowrap align="left">ｺｰﾄﾞ出力</td>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_FIELD %>"> 
		<td nowrap align="left">ﾌｫｰﾏｯﾄ</td>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_FIELD %>"> 
		<td nowrap align="left">ﾀｲﾄﾙ出力</td>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td nowrap align="center" colspan="3"><font color="white">項目説明</font></td></tr>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">仕入先の一覧を一度に表示する件数です</td></tr>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">検索条件</font></td>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">業態ｵｰﾀﾞﾌﾞｯｸ／店舗ｵｰﾀﾞﾌﾞｯｸの切替<br>
			<font color="red">注)業態ｵｰﾀﾞﾌﾞｯｸについて<br>
			&nbsp;&nbsp;&nbsp;配送部門は表示できません。配送設定されている食材は主仕入先で表示されます<br>
			</font></td></tr>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｺｰﾄﾞ出力</font></td>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">ｵｰﾀﾞﾌﾞｯｸに出力する食材ｺｰﾄﾞの指定</td></tr>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾌｫｰﾏｯﾄ</font></td>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">出力するｵｰﾀﾞﾌﾞｯｸの用紙ｻｲｽﾞ<br>
			<font color="red">表示内容も異なりますので用途に合わせて選択してください</font></td></tr>
	<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾀｲﾄﾙ出力</font></td>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">ｵｰﾀﾞﾌﾞｯｸに出力するﾀｲﾄﾙを指定できます<br>
			&nbsp;※ﾀｲﾄﾙを登録するには右上ﾀｲﾄﾙ登録をｸﾘｯｸ</td></tr>
	</table><br>
 	<input type="button" name="btnClose" onclick="parent.close();" value="閉じる">
	</center>
</BODY>
</HTML>
