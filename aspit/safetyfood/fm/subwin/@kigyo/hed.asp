<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../ss_subwin.css">

<script Language="JavaScript">
<!--

-->
</script>
</head>

<%
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
	%>
	<body bgcolor="papayawhip">

	<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table width="240px" height="20px" class="tblTitle" align="center">
		<tr class="tdHead">
			<td align="center"><font color="white">企業選択</font></td>
		</tr>
	</table>
			
	<table width="240px" height="20px" class="tblTitle" align="center">
		<tr>
			<td nowrap width="65px" class="tdHead">表示件数</td>
			<td nowrap class="tdHead">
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
			<td nowrap width="65px" class="tdHead">
				<font color="white">コード</font>
			</td>
			<td nowrap class="tdData">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
			</td>
		</tr>
		<tr>
			<td nowrap width="65px" class="tdHead"><font color="white">名称</font></td>
			<td nowrap class="tdData">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
			</td>
		</tr>
	</table>
	</form>
	</body>
	</html>
<%
end sub
%>
