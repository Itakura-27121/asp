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
<%
Dim xTblWidth
Dim xColWidth

if  Request("hidProcId") = "GAF244" and Request("hidrdoJyoken") = 1 then
	xTblWidth = "970px"
	xColWidth = "90px"
	
	dim xZenYosanhi
	if ccur(Request("hidSumZenNebikiYosan")) = 0 then
		xZenYosanhi = 0
	else
		xZenYosanhi = ccur(Request("hidSumNebikiYosan"))/ccur(Request("hidSumZenNebikiYosan"))*100
	end if
else
	xTblWidth = "700px"
	xColWidth = "100px"
end if
%>

<table width="<%=xTblWidth%>" height="24px" ALIGN="center" VALIGN="bottom" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="50px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>"  nowrap><font color="white">Œ</font></td>
		<%if Request("hidrdoJyoken") = 1 then%>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”N—\Z‹àŠz</font></td>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”NÀÑ‹àŠz</font></td>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”N’B¬—¦</font></td>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">“–”N—\Z‹àŠz</font></td>
		<%else%>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”N—\Z‹q”</font></td>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”NÀÑ‹q”</font></td>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”N’B¬—¦</font></td>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">“–”N—\Z‹q”</font></td>
		<%end if%>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<% =SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”N—\Z”ä</font></td>
		<td WIDTH="<%=xColWidth%>" height="24px" align="center" bgcolor="<% =SELL_TABLE_TITLE%>" nowrap><font color="white">\¬”ä</font></td>
		<%
		'’lˆø—\Z
		if Request("hidProcId") = "GAF244" and Request("hidrdoJyoken") = 1 then%>
		
		<td WIDTH="110px" height="24px" align="center" bgcolor="<% =SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”N’lˆø—\Z‹àŠz</font></td>
		<td WIDTH="110px" height="24px" align="center" bgcolor="<% =SELL_TABLE_TITLE%>" nowrap><font color="white">“–”N’lˆø—\Z‹àŠz</font></td>
		<td WIDTH="100px" height="24px" align="center" bgcolor="<% =SELL_TABLE_TITLE%>" nowrap><font color="white">‘O”N’lˆø—\Z”ä</font></td>
		<%end if%>
	</tr>
	<tr>
		<td WIDTH="50px" height="24px" align="center" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">‡Œv</font></td>		
		<td width="<%=xColWidth%>" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenYosan"><%=formatnumber(Request("hidSumZenYosan"),0,-1,0,-1)%></font></td>
		<td width="<%=xColWidth%>" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenJisseki"><%=formatnumber(Request("hidSumZenJisseki"),0,-1,0,-1)%></font></td>
		<td width="<%=xColWidth%>" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenTasseiritu"><%=formatnumber(Request("hidSumZenTasseiritu"),2,-1,0,0)%>%</font></td>
		<td width="<%=xColWidth%>" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumTouYosan"><%=formatnumber(Request("hidSumTouYosan"),0,-1,0,-1)%></font></td>
		<td width="<%=xColWidth%>" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenYosanhi"><%=formatnumber(Request("hidSumZenYosanhi"),2,-1,0,0)%>%</font></td>
		<td width="<%=xColWidth%>" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumKoseihi"><%=Request("hidSumKoseihi")%></font></td>
		<%
		'’lˆø—\Z
		if Request("hidProcId") = "GAF244" and Request("hidrdoJyoken") = 1 then
		%>
		<td width="110px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenNebikiYosan"><%=formatnumber(Request("hidSumZenNebikiYosan"),0,-1,0,-1)%></font></td>
		<td width="110px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumNebikiYosan"><%=formatnumber(Request("hidSumNebikiYosan"),0,-1,0,-1)%></font></td>
		<td width="100px" height="24px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><font id="idSumZenNebikiYosanhi"><%=formatnumber(xZenYosanhi,2,-1,0,0)%>%</font></td>
		<%end if%>

	</tr>
</table>
</BODY>
</HTML>
