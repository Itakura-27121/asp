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

	<form name="frmClear" action="body.asp?" target="fraBody">
	<table width="100%">
	<tr>
		<td align="left">
			<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" id="button1" name="btnSerch"
			 onclick="if(ChkSearch()){parent.fraHed.frmSearch.submit();}">
			<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="button1" name="btnReset"
			 onclick="frmClear.submit();parent.fraHed.frmSearch.reset();"></td>
		<td align="right">
			<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()"></td></tr>
	</table>
	</form>
	
<script language="JavaScript">
<%	call csFuncChkSyokuzaiCd %>

//検索内容のチェック
function ChkSearch()
{
	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtFrom,'企業食材ｺｰﾄﾞ',true)==false){return false;}	
	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtTo,'企業食材ｺｰﾄﾞ',true)==false){return false;}	
	//全角から半角へ変更(From)
	<% 'csToHankaku "parent.fraHed.document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% 'csIsNumeric "parent.fraHed.document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% 'csToHankaku "parent.fraHed.document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% 'csIsNumeric "parent.fraHed.document.frmSearch.txtTo" %>
	//大小比較チェック
	<% 'csNumcompare "parent.fraHed.document.frmSearch.txtFrom","parent.fraHed.document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKana" %>
	//規格検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKikaku" %>
	return true;
}
//-->
</script>

</body>
</html>
