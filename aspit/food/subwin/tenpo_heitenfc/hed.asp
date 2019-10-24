<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : hed.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/03/02 Ver 9.3.2 引数apstrMultiFlg、apstrNoselectValueの追加 by 大庭
'************************************************************************
%>
<HTML>
<HEAD>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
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

	<FORM action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFlg=<%=Request.QueryString("apstrFlg")%>&apstrTenpoKbn=<%=Request.QueryString("apstrTenpoKbn")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrMultiFlg=<%=Request.QueryString("apstrMultiFlg")%>&apstrNoselectValue=<%=Request.QueryString("apstrNoselectValue")%>" 
		method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="270px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white>店舗選択</FONT></TD>
		</TR>
	</TABLE>
			
	<table WIDTH="270px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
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
