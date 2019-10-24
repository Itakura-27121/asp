<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴		: 2003/02/25 Ver 001 版数を001とする  by 不老
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim xKigyo()
Dim xCnt

	xStr = "SELECT AK_日別売上F.企業CD, 企業略称"
	xStr = xStr & " FROM AK_日別売上F"
	xStr = xStr & " LEFT JOIN M_企業 ON M_企業.企業CD = AK_日別売上F.企業CD"
	xStr = xStr & " GROUP BY AK_日別売上F.企業CD, 企業略称"
	xStr = xStr & " ORDER BY AK_日別売上F.企業CD, 企業略称"
	
	call cfMkArraySearchData(xStr,xCnt,xKigyo,true)

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
</head>
<body>
	<Table width="100%" height="100%">
	<tr align="center">
		<td>
		<form action="list.asp" method="POST" name="frmSearch" target="fraList">
			<table width="250px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td WIDTH=60px align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">表示件数</font></td>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
						<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x">
						<option value="5">5</option>
						<option value="10">10</option>
						<option value="15" selected>15</option>
						<option value="20">20</option>
						<option value="25">25</option>
						</select><font color="black">件</font>
					</td>
				</tr>
				<tr>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">企業名</font></td>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
						<select size="1" id="selKigyo" name="selKigyo" style="HEIGHT: 22px; WIDTH:100%">
<%
	 call csMakeList(xKigyo,0,1,null,true,xCnt) 
%>
					</select></td>
				</tr>
				<tr>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">表示順</font></td>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
						<input type="radio" name="radOrder" value="0" checked>企業･店舗
						<input type="radio" name="radOrder" value="1">売上日
					</td></tr>		
			</table>
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidKoushinCnt" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
			<input type="hidden" name="hidUpdt" value="0">
		</form>
		</td>
	</tr>
	</table>
</body>

</html>


