<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</HEAD>

<BODY>
<form name="frmMid">
<table ALIGN="center"  VALIGN="top" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<% '---ins-sta 2001/11/30 by ‚É‚µ‚Ş‚ç%>
	<tr width="710px">
		<td align="center" width=110px rowspan="2" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">”„ã“ú•ñ</font></td>
		<td align="center" width=200px bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">‘”„ã</font></td>
		<td align="center" width=200px bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">ƒ”„ã</font></td>
		<td align="center" width=200px bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">‡Œv</font></td>
	</tr>
	<tr align="right" height="20px">
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiSouriage"),0,,-1) %></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><%=FormatNumber(request("hidHiJnuriage"),0,,-1)%></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiKei"),0,,-1) %></td>
	</tr>
<% '---ins-end 2001/11/30 %>
</table>
</form>
</BODY>
<script language="javascript">
<!--
	//“Ç‚İ‚İŒã
	parent.fraMeisai.document.frmMeisai.hidFlg.value = 0;
-->
</script>
</HTML>
