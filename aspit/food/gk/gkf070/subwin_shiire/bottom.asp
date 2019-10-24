<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</HEAD>

<BODY>
<form name="fraClear" action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>" target="fraBody">
</form>
<form name="frmBottom">
<table width="100%">
<tr>
	<td align="left">
	<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="if(ChkSearch()){parent.frahead.document.frmSearch.submit();}" id=button1 name=btnSerch>
	<INPUT type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="document.fraClear.submit();parent.frahead.document.frmSearch.reset();" id=button1 name=btnReset>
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
	<% csToHankaku "parent.frahead.document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "parent.frahead.document.frmSearch.txtTo" %>
	if (parent.frahead.document.frmSearch.hidSort.value=="0"){
		//数値チェック(From)
		<% csIsNumeric "parent.frahead.document.frmSearch.txtFrom" %>
		//数値チェック(To)
		<% csIsNumeric "parent.frahead.document.frmSearch.txtTo" %>
	}
	//大小比較チェック
	<% csNumcompare "parent.frahead.document.frmSearch.txtFrom","parent.frahead.document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.frahead.document.frmSearch.txtKana" %>
	return true;
}

-->
</script>