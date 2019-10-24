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
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
function ajVisible(){
	//document.all.idDay.style.visibility = "hidden";setTimeout("ajHidden()",500);
}
function ajHidden(){
	//document.all.idDay.style.visibility = "visible";setTimeout("ajVisible()",500);
}
//-->
</SCRIPT>
</head>

<body onload="ajVisible();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="100%">
	<tr valign="top">
		<td width="190px">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
			<tr><td NOWRAP valign="top">
				<!--タイトル画像-->
				<img SRC="images/hachujokyoichiran_title.gif" WIDTH="180" HEIGHT="40"></td></tr>
			</table>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" width="100%">
			<td NOWRAP valign="top" width="50px">発注日：</td>
			<td NOWRAP valign="top"><font color="red"><b id="idDay"></b></font></td></tr></table></td>	
		<td>
			<!--ログイン情報-->
			<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" nowrap>
					<font color="white">USER</font></td>
				<td colspan="3" NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>">
					<% = Session("LogonID") %></td></tr>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" NOWRAP>
					<font color="white">企業名</font></td>
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<% = Session("wk_ComName") %></td>
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="45px" NOWRAP>
					<font color="white">店舗名</font></td>
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<% = Session("wk_BrcName") %></td></tr>
			</table></td></tr>
	</table>

</body>
</html>