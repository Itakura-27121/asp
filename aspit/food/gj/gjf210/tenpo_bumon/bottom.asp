<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<body>
<form name="fraClear" action="body.asp?apstrKigyo=<%=Request.QueryString("selKigyo")%>&selEigyo=<%=Request.QueryString("selEigyo")%>&selHaisoG=<%=Request.QueryString("selHaisoG")%>&selHaisoR=<%=Request.QueryString("selHaisoR")%>&selBaseDate=<%=Request.QueryString("selBaseDate")%>&selTenpoBumon=<%=Request("selTenpoBumon")%>&selKSyokuzai=<%=Request("selKSyokuzai")%>" target="fraBody">
	<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">
</form>
<form name="frmBottom">
<input type="hidden" id="text1" name="hidCd">
<input type="hidden" id="text2" name="hidNm">
<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">
<table width="100%">
<tr>
	<td align="left">
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="if(ChkSearch()){parent.fraHed.document.frmSearch.submit();}" id="button1" name="btnSerch">
	<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();" id="button1" name="btnReset">
	</td>
	<td align="right">
	<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()">
	</td>
</tr>
</table>
</form>
</body>
</html>

<script language="JavaScript">
//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsNumeric "parent.fraHed.document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsNumeric "parent.fraHed.document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "parent.fraHed.document.frmSearch.txtFrom","parent.fraHed.document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKana" %>
	document.frmBottom.btnSerch.value = "検索"
	return true;
}

-->
</script>