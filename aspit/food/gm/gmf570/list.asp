<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　	: list.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索条件表示
'*  備考　　　　	:
'*  更新履歴　　	: 2001/07/13 Ver 001 版数を001とする  by 山村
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
	<center>
	<!--情報-->
	<table WIDTH="60px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action="table.asp" method="post" name="frmKensaku" target="fraTable">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">表示件数</font></td></tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
				<select size="1" name="hidHyojiKensu" style="WIDTH:45px">
						<option value=5>5</option>
						<option value=10 selected>10</option>
						<option value=15>15</option>
						<option value=20>20</option>
						<option value=25>25</option></select>件</td>
			<input type="hidden" name="hidGyotaiCd" value="<%=Request("hidGyotaiCd")%>">
			<input type="hidden" name="hidMenuCd" value="<%=Request("hidMenuCd")%>"></tr></form>
	<form action="update.asp" method="post" name="frmUpdate" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidGyotaiCd" value="<%=Request("hidGyotaiCd")%>">
		<input type="hidden" name="hidMenuCd" value="<%=Request("hidMenuCd")%>"></form>

	</table>
	</center>
</body>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</html>
