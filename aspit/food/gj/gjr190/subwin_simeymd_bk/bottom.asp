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
'*	ファイル名	: bottom.asp
'*	機能概要	: 締日時検索画面のフッタを表示
'*	備考		:
'*	更新履歴	: Rev 12.8.10 バックアップセンター対応 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
</head>

<body>
<form name="fraClear" action="body.asp?amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" target="fraBody">
</form>
<form name="frmBottom">
<input type="hidden" id="text1" name="hidCd">
<input type="hidden" id="text2" name="hidNm">
<table width="100%">
<tr>
	<td align="left">
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="javascript:if (parent.fraHed.afInputChk()==true){parent.fraHed.document.frmSearch.submit();}" id="button1" name="btnSerch">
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
	//大小比較チェック
	//<% csNumcompare "parent.fraHed.document.frmSearch.txtFrom","parent.fraHed.document.frmSearch.txtTo" %>
	
	return true;
}

-->
</script>
