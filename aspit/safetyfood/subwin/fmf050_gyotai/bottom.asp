<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : bottom.asp
'*  機能概要    : 業態検索ウィンドウ（bottom部）
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../ss_subwin.css">
</head>

<body>
<form name="fraClear" action="body.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>" target="fraBody">
</form>
<form name="frmBottom">
<table width="100%">
<tr>
	<td align="left">
	<input type="button" value="検索" style="width:80px;height:23px;background-color:tomato;color:white;"
		onclick="if(ChkSearch()){parent.fraHed.asjSetCookie();parent.fraHed.document.frmSearch.submit();}" id=button1 name=button1>
	<input type="button" value="クリア" style="width:80px;height:23px;background-color:tomato;color:white;"
		onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();" id=button2 name=button2>
	</td>
	<td align="right">
		<input type="button" value="閉じる" name="btnClose" style="width:80px;height:23px;background-color:tomato;color:white;" onclick="parent.close()">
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
	return true;
}

-->
</script>
