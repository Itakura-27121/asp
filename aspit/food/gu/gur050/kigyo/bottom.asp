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
'*  ファイル名　　: bottom.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<%= SUBWIN_STYLESHEET %>">
</head>
<body>
<form name="fraClear" action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" target="fraBody">
</form>
<form name="frmBottom">
	<table width="100%">
	<tr>
		<td align="left">
			<input type="button" value="検索"   style="height:25px; width:70px;" name="btnSerch"
			 onclick="if(ChkSearch()){parent.fraHed.document.frmSearch.submit();}">
			<input type="button" value="クリア" style="height:25px; width:70px;" name="btnReset"
			 onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset(); ">
		</td>
		<td align="right">
			<input type="button" value="閉じる" style="height:25px; width:70px;" name="btnClose"
			 onclick="parent.close();">
		</td>
	</tr>
	</table>
</form>
</body>
</html>

<script language="JavaScript">
<!--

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