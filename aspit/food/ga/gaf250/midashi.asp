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

<table WIDTH="600px" height="24px" ALIGN="center" VALIGN="bottom" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="80px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>"  nowrap><font color="white">月</font></td>
		<%if Request("rdoJyoken") = 1 then%>
		<td WIDTH="150px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">前年平均売上金額</font></td>
		<td WIDTH="100px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">構成比</font></td>
		<td WIDTH="150px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">当年平均売上金額</font></td>
		<td WIDTH="100px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">構成比</font></td>
		<%else%>
		<td WIDTH="150px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">前年平均客数</font></td>
		<td WIDTH="100px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">構成比</font></td>
		<td WIDTH="150px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">当年平均客数</font></td>
		<td WIDTH="100px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">構成比</font></td>
		<%end if%>
	</tr>
	<tr>
		<td WIDTH="80px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">合計</font></td>		
		<td width="150px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumUriage_Last"><%=formatnumber(Request("idSumUriage_Last"),0,-1,0,-1)%></font></td>
		<td width="100px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumKoseihi_Last"><%=Request("idSumKoseihi_Last")%></font></td>
		<td width="150px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumUriage_This"><%=formatnumber(Request("idSumUriage_This"),0,-1,0,-1)%></font></td>
		<td width="100px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumKoseihi_This"><%=Request("idSumKoseihi_This")%></font></td>
	</tr>
</table>
</BODY>
</HTML>
