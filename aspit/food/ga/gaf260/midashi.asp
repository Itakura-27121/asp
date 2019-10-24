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
<%if Request("hidProcId") = "GAF264" and Request("hidrdoJyoken") = 1 then%>
<table WIDTH="950px" height="24px" ALIGN="center" VALIGN="bottom" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<%else%>	
<table WIDTH="730px" height="24px" ALIGN="center" VALIGN="bottom" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<%end if%>	
	<tr>
		<td WIDTH="80px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>"  nowrap><font color="white">日</font></td>
		<td WIDTH="45px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">曜日</font></td>
		<%if Request("hidrdoJyoken") = 1 then%>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年予算金額</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年実績金額</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年達成率</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">当年予算金額</font></td>
		<%else%>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年予算客数</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年実績客数</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年達成率</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">当年予算客数</font></td>
		<%end if%>
		
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年予算比</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">構成比</font></td>
		<%if Request("hidProcId") = "GAF264" and Request("hidrdoJyoken") = 1 then%>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年値引<br>予算金額</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">当年値引<br>予算金額</font></td>
		<td WIDTH="90px" height="30px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap><font color="white">前年値引<br>予算比</font></td>
		<%end if%>
	
	</tr>
	<tr>
		<td WIDTH="105px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>" nowrap colspan="2"><font color="white">合計</font></td>		
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenYosan"><%=formatnumber(Request("hidSumZenYosan"),0,-1,0,-1)%></font></td>
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenJisseki"><%=formatnumber(Request("hidSumZenJisseki"),0,-1,0,-1)%></font></td>
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenTasseiritu"><%=formatnumber(Request("hidSumZenTasseiritu"),2,-1,0,0)%>%</font></td>
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumTouYosan"><%=formatnumber(Request("hidSumTouYosan"),0,-1,0,-1)%></font></td>
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenYosanhi"><%=formatnumber(Request("hidSumZenYosanhi"),2,-1,0,0)%>%</font></td>
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumKoseihi"><%=Request("hidSumKoseihi")%></font></td>
		
		<%if Request("hidProcId") = "GAF264" and Request("hidrdoJyoken") = 1 then
		
		dim xZenYosanhi
		if ccur(Request("hidSumZenNebikiYosan")) = 0 then
			xZenYosanhi = 0
		else
			xZenYosanhi = ccur(Request("hidSumNebikiYosan"))/ccur(Request("hidSumZenNebikiYosan"))*100
		end if
		
		%>
			
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenNebikiYosan"><%=formatnumber(Request("hidSumZenNebikiYosan"),0,-1,0,-1)%></font></td>
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumNebikiYosan"><%=formatnumber(Request("hidSumNebikiYosan"),0,-1,0,-1)%></font></td>
		<td width="90px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenNebikiYosanhi"><%=formatnumber(xZenYosanhi,2,-1,0,0)%>%</font></td>
		
		<%end if%>
	</tr>
</table>
</BODY>
</HTML>
