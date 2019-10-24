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
'*  機能概要　　　: タイトル表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</script>
</head>

<body onload="asjSubmit();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<tr>
		<td NOWRAP width="190px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/gmfe60.gif" WIDTH="170" HEIGHT="40"></td></tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">USER</font></td>
			<td colspan="3" bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="200px">
				<% = Session("LogonID") %></td></tr>
		<tr height="20px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">企業名</font></td>
			<td colspan="3" bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="200px">
				<% = Session("wk_ComName") %></td></tr>
		<tr height="20px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">店舗名</font></td>
			<td colspan="3" bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="200px">
				<% = Session("wk_BrcName") %></td></tr>
		<form name="frmList" target="fraList" action="list.asp" method="post">
			<input type="hidden" name="hidDispPhase" value= "0">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selHyoujiKensuList">
		</form>		
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
		</form>
		<form name="frmShiborikomi" target="fraShiborikomi" action="shiborikomi.asp" method="post">
			<input type="hidden" name="selShiborikomiKensu">
		</form>
	</table>
</body>

<script Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化

function asjSubmit()
{
	frmList.submit();
	frmCommand.submit();
}
//-->
</script>
</html>
