<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../../../common/ss_fm.css">
</head>

<body bgcolor="papayawhip">
<form name="fraClear" action="../../fmf050/maker/body.asp?txtMakerNm=<%=Request.QueryString("txtMakerNm")%>" target="fraBody">
</form>
<form name="frmBottom">
<input type="hidden" id="text1" name="hidCd">
<input type="hidden" id="text2" name="hidNm">
<table width="320px">
<tr>
	<td align="left">
			<input type="button" value="検索" 
			style="width:80px;height:23px;background-color:tomato;color:white;" 
			onclick="if(ChkSearch()){parent.fraHed.asjSetCookie();parent.fraHed.document.frmSearch.submit();}" id="button1" name="btnSerch">
			<input type="button" value="クリア" 
			style="width:80px;height:23px;background-color:tomato;color:white;" 
			onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();" id="button1" name="btnReset">
	</td>
	<td align="right">
			<input type="button" value="閉じる" id="btnClose" name="btnClose" 
			style="width:80px;height:23px;background-color:tomato;color:white;" 
			onclick="parent.close()">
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
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKana" %>
	return true;
}

-->
</script>