<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
	Call csSetCookie
	Call csGetCookie
%>
<html>
<head>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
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

<%
	'メイン
	Call asMain

Sub asMain()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'HTML文作成
%>
<body bgcolor="papayawhip" onload="asjGetCookie();">
<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table class="tblTitle" width="290px" height="20px" align="center">
	<tr>
		<td class="tdHead" align="center"><font color="white">企業選択</font></td>
	</tr>
	</table>	
	<table class="tblTitle" width="290px" height="20px" align="center">
	<tr>
		<td class="tdHead" nowrap width="65px">表示件数</td>
		<td class="tdHead" nowrap>
			<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="width:45px">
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
			<font color="white">コード</font>
		</td>
		<td class="tdData" nowrap>
			<input type="text" name="txtFrom" maxlength="8" style="height:22px; width:63px; text-align:right">
			～
			<input type="text" name="txtTo" maxlength="8" style="height:22px; width:63px; text-align:right">
		</td>
	</tr>
	<tr>
		<td class="tdHead" nowrap width="65px">
			<font color="white">名称</font>
		</td>
		<td class="tdData" nowrap>
			＊<input type="text" name="txtKana" style="height:22px; width:135px;">＊
		</td>
	</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>
