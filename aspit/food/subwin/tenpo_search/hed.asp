<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</head>

<%
	'メイン
	call asMain

Sub asMain()

	'HTML文作成
%>
<body bgcolor="papayawhip">

	<form action="body.asp" method="post" name="frmSearch" target="fraBody">
	<table WIDTH="100%" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
	 bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
	<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">店舗選択</font></td></tr>
	</table>
			
	<table WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	 bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
	<tr height="24px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件</td></tr>
	<tr height="24px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 40px" maxlength="4" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 40px" maxlength="4" style="text-align:right"></td></tr>
	<tr height="24px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">名称</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 170px">＊
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
			<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
			<input type="hidden" name="ctlTenpoCd" value="<%=Request("ctlTenpoCd")%>">
			<input type="hidden" name="hidShiiresakiCd" value="<%=Request("hidShiiresakiCd")%>">
            <input type="hidden" name="hidClosedTempoFlg" value="<%=Request("hidClosedTempoFlg")%>">
			</td></tr>
	</table>	
	</form>
	
</body>
</html>
<%
end sub
%>
