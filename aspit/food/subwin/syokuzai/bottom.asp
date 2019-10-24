<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>

<BODY>
<form name="fraClear" target="fraBody" 
	action="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&cgstrNohinbiY=<%=Request.QueryString("cgstrNohinbiY")%>&cgstrNohinbiM=<%=Request.QueryString("cgstrNohinbiM")%>&cgstrNohinbiD=<%=Request.QueryString("cgstrNohinbiD")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>&cgintFlg=<%=Request.QueryString("cgintFlg")%>">
</form>
<form name="frmBottom">
<table width="100%">
<tr>
	<td align="left">
	<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="if(ChkSearch()){parent.fraHed.document.frmSearch.submit();}" id=button1 name=btnSerch>
	<INPUT type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();" id=button1 name=btnReset>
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