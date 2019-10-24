<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>	
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
var varPhase='';
var varBaseDay='';
var varUpdFlg=false;
var varGamenFlg=false;
//-->
</script>
</head>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<!--タイトル画像-->
		<td NOWRAP valign="top">
			<img SRC="images/ghf200.gif" WIDTH="227" HEIGHT="40"></td></tr>
	</table>

	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap width="60px">
			<font color="white">USER</font></td>
		<td colspan="3" NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>">
			<% = Session("LogonID") %></td></tr>
	<tr height="23px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP width="60px">
			<font color="white">企業名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_ComName") %></td></tr>
	<tr height="23px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP width="60px">
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>			
	</table>

	<p>
	<!--発注日-->
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1" width="100%">
	<td NOWRAP valign="top" width="50px">発注日：</td>
	<td NOWRAP valign="top">
		<font color="red"><b id="idDay">
		<% = left(Request("hidHattyuDay"),4) & "年" & mid(Request("hidHattyuDay"),6,2) & "月" & right(Request("hidHattyuDay"),2) & "日 (" & WeekDayName(WeekDay(Request("hidHattyuDay")),true) & ")" %></b></font>
		</td></tr></table>		

</body>
</html>
