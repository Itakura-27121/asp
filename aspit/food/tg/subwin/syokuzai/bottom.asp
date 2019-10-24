<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<body bgcolor="papayawhip">
<form name="fraClear" target="fraBody" action="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>&amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>&amp;cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>&amp;cgstrHaisoPatternCd=<%=Request.QueryString("cgstrHaisoPatternCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
</form>
<form name="frmBottom">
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
<%	call csFuncChkSyokuzaiCd %>

//検索内容のチェック
function ChkSearch()
{	
	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtFrom,'コード',true)==false){return false};
	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtTo,'コード',true)==false){return false};
	return true;
}

-->
</script>