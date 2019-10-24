<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = "../" & SUBWIN_STYLESHEET %>">
<script Language="JavaScript">
<!--
// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function afGetCookie()
{
var xValue;

	//表示件数
	xValue = csGetCookie("DefaultKensuK_orderbook");
	if (xValue=="") {
		xValue=10;
	}
	for (var apIdx = 0; apIdx < frmSearch.selHyoujiKensuList.length; apIdx++) {
		if (frmSearch.selHyoujiKensuList[apIdx].value == xValue) {
			frmSearch.selHyoujiKensuList[apIdx].selected = true;
		} else {
			frmSearch.selHyoujiKensuList[apIdx].selected = false;
		}
	}
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function afSetCookie()
{

	var apintKensu = frmSearch.selHyoujiKensuList[frmSearch.selHyoujiKensuList.selectedIndex].value;
	csSetCookie("DefaultKensuK_orderbook",apintKensu);	
	return true;
}
-->
</script>
</head>

<%
	
	Call csSetCookie
	Call csGetCookie
	
	'メイン
	call asMain

Sub asMain()

Dim apintidx

	'HTML文作成
	%>
	<body bgcolor="papayawhip" onload="afGetCookie();">
	<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
	</div>
	<form action="body.asp?cgShiiresakiCd=<%=Request.QueryString("cgShiiresakiCd")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="420px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">食材選択</font></td>
		</tr>
	</table>
			
	<table WIDTH="420px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13">
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">名称</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
			</td>
		</tr>	
	</table>
	</form>
	</body>
	</html>
<%
end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2013/06/17 Rev 13.6.17 （新規作成）センターフィー対応(広島駅弁当) by 酒匂
'************************************************************************
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
