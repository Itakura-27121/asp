<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : head.asp
'*  機能概要    : 業態検索ウィンドウ（head部）
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
	Call csSetCookie
	Call csGetCookie
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../ss_subwin.css">
<script Language="JavaScript">
<!--
//クッキー保存
function asjSetCookie(){
	csSetCookie('PopDispNum',document.frmSearch.selHyoujiKensuList.selectedIndex);
}

//クッキー保存値取得
function asjGetCookie(){
	var selIdx = "";
	selIdx = csGetCookie("PopDispNum");
	if (selIdx == "") {
		selIdx = "1";
	}
	document.frmSearch.selHyoujiKensuList.selectedIndex = selIdx;
}
-->
</script>
</head>
<body bgcolor="papayawhip" onload="asjGetCookie();">
<form action="body.asp" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table class="tblTitle" width="290px" height="20px" align="center">
	<tr>
		<td class="tdHead" align="center">
			業態選択
		</td>
	</tr>
	</table>
	<table class="tblTitle" width="290px" height="20px" align="center">
	<tr>
		<td class="tdHead" nowrap width="65px">
			表示件数
		</td>
		<td class="tdData" nowrap>
			<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="width:45px;">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件
		</td>
	</tr>
	<tr>
		<td class="tdHead" nowrap width="65px">
			コード
		</td>
		<td class="tdData" nowrap>
			<input type="text" name="txtFrom" maxlength="4" style="height:22px; width:43px; text-align:right;">
			～
			<input type="text" name="txtTo" maxlength="4" style="height:22px; width:43px; text-align:right;">
		</td>
	</tr>
	<tr>
		<td class="tdHead" nowrap width="65px">
			略称
		</td>
		<td class="tdData" nowrap>
			＊<input type="text" name="txtKana" maxlength="20" style="height:22px; width:180px;">＊
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidKitenDay" value=<%=Request("hidKitenDay")%>>
</form>
</body>
</html>
