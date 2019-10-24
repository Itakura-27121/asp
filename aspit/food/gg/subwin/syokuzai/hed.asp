<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: hed.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 食材検索入力画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/13 Rev 1.0.0 版数を001とする
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<HTML>
<HEAD>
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

	<FORM action="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>
						  &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
						  &cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>
						  &cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>
						  &cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="300px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white>食材選択</FONT></TD>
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
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 100px" maxlength=13>
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 100px" maxlength=13>
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>名称</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
			</TD>
		</TR>
	</TABLE>
<% if SESSION("PROCID") = "GGF030" or SESSION("PROCID") = "GGF310" then %>
	<p>	
	<table WIDTH="300px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
		<TR>
		<TD width=62px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<FONT color=white>単価</FONT>
		</TD>
		<TD align=center bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<input type="radio" value="0" name="rdoChkTanka" onclick="hidChkTanka.value=0" checked >振替単価
			<input type="radio" value="1" name="rdoChkTanka" onclick="hidChkTanka.value=1" >マスタ単価
		</TD>
		</TR>
	</TABLE>
<% end if %>
		<input type="hidden" name="hidChkTanka" value="0">		
	</FORM>
	</BODY>
	</HTML>
<%
end sub
%>
