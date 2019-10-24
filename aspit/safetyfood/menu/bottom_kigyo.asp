<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="ss_subwin.css">
</HEAD>

<BODY>
<form name="fraClear" action="body_kigyo.asp?selKigyo=<%=Session("ComCD")%>" target="fraBody">
</form>
<form name="frmBottom">
<INPUT type=hidden id=text1 name=hidCd>
<INPUT type=hidden id=text2 name=hidNm>
<table width="100%">
<tr>
	<td align="left">
	<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="if(ChkSearch()){parent.fraHeadK.document.frmSearch.submit();}" id=button1 name=btnSerch>
	<INPUT type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="parent.fraHeadK.document.frmSearch.reset()" id=button1 name=btnReset>
	</td>
	<td align="right">
	<INPUT type=button value=閉じる name=btnClose style="HEIGHT: 25px; WIDTH: 70px"
		onclick="parent.close()">
	</td>
</tr>
</table>
</form>
</BODY>
</HTML>

<script language="JavaScript">
//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "parent.fraHeadK.document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsNumeric "parent.fraHeadK.document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "parent.fraHeadK.document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsNumeric "parent.fraHeadK.document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "parent.fraHeadK.document.frmSearch.txtFrom","parent.fraHeadK.document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHeadK.document.frmSearch.txtKana" %>
	return true;
}

-->
</script>