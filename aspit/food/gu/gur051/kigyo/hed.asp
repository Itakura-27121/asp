<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: hed.asp
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 14.3.28 新規作成 by 森川
'*                : Rev 24.1.24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<%= SUBWIN_STYLESHEET %>">
<script Language="JavaScript">
<!--

-->
</script>
</head>

<body bgcolor="papayawhip">

<%'★検索実行時フォーム★%>
<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="frmSearch" target="fraBody">

	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber"     value="0">
    <input type="hidden" name="isChoai"          value="<%=Request.QueryString("isChoai")%>" >

	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<%= SUBWIN_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<%= SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%= SUBWIN_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<%= SUBWIN_TABLE_TITLE %>">
			<td align="center"><font color=white>企業選択</font></td>
		</tr>
	</table>

	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<%= SUBWIN_TABLE_BORDERCOLOR %>"
	 bordercolordark="<%= SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%= SUBWIN_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="65px" bgcolor="<%= SUBWIN_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap bgcolor="<%= SUBWIN_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="width:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件
			</td>
		</tr>
		<tr>
			<td nowrap width="65px" bgcolor="<%= SUBWIN_TABLE_TITLE %>">
				<font color=white>コード</font>
			</td>
			<td nowrap bgcolor="<%= SUBWIN_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="height:22px; width:63px; text-align:right;" maxlength="8">
				～
				<input type="text" name="txtTo"   style="height:22px; width:63px; text-align:right;" maxlength="8">
			</td>
		</tr>
		<tr>
			<td nowrap width="65px" bgcolor="<%= SUBWIN_TABLE_TITLE %>">
				<font color=white>略称</font>
			</td>
			<td nowrap bgcolor="<%= SUBWIN_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="height:22px; width:135px;">＊
			</td>
		</tr>
	</table>
</form>
</body>
</html>

