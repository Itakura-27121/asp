<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<HTML>
<HEAD>
<%
'************************************************************************
'*  ファイル名　  : body.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面表示
'*  備考　　　　　: 優先出力CD（仕入先CD/自社仕入先CD）の切替機能付き
'*  　　　　　　　:
'*  更新履歴　　　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
'************************************************************************
%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
</HEAD>

<%
	
	'メイン
	call asMain

Sub asMain()
	'HTML文作成
	%>
	<BODY bgcolor="papayawhip">

	<FORM action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="300px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white>仕入先選択</FONT></TD>
		</TR>
	</TABLE>
			
	<table WIDTH="300px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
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
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>略称</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>優先出力<br>コード</FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			<%if request("hidSort") = "0" then%>
				<input type="radio" name="rdoSort" value="0" onclick="hidSort.value=0;" checked>仕入先コード
				<input type="radio" name="rdoSort" value="1" onclick="hidSort.value=1;">自社仕入先コード
			<%else%>
				<input type="radio" name="rdoSort" value="0" onclick="hidSort.value=0;">仕入先コード
				<input type="radio" name="rdoSort" value="1" onclick="hidSort.value=1;"checked>自社仕入先コード			
			<%end if%>	
				<input type="hidden" name="hidSort" value="<%=request("hidSort")%>">
			</td>
		</TR>		
	</TABLE>
	</FORM>
	</BODY>
	</HTML>
<%
end sub
%>
