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
<form name="frmClear" action="body.asp" target="fraBody">
	<input type="hidden" name="hidPhase" value="<%=Request.QueryString("hidPhase")%>">
</form>
<form name="frmBottom">
<INPUT type=hidden id=text1 name=hidCd>
<INPUT type=hidden id=text2 name=hidNm>
<table width="450px" align="center">
<tr>

	<td align="right">
	<INPUT type=button value=•Â‚¶‚é name=btnClose style="HEIGHT: 25px; WIDTH: 70px"
		onclick="parent.close()">
	</td>
</tr>
</table>
</form>
</BODY>
</HTML>
