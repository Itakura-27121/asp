<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
</HEAD>

<%
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
	%>
	<BODY bgcolor="papayawhip">

	<FORM action="body.asp?apstrKigyo=<%=Request.QueryString("selKigyo")%>&selEigyo=<%=Request.QueryString("selEigyo")%>&selHaisoG=<%=Request.QueryString("selHaisoG")%>&selHaisoR=<%=Request.QueryString("selHaisoR")%>&selBaseDate=<%=Request.QueryString("selBaseDate")%>&selKSyokuzai=<%=Request.QueryString("selKSyokuzai")%>" 
			method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">
	<table WIDTH="240px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white>店舗選択</FONT></TD>
		</TR>
	</TABLE>
			
	<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align="center">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor=<% = SUBWIN_TABLE_TITLE %> >
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>" >
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件
			</td>
		</tr>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>コード</FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>名称</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
			</TD>
		</TR>
	</TABLE>
	</FORM>
	</BODY>
	</HTML>
<%
end sub
%>
