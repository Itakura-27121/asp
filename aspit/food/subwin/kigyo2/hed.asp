<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名      : hed.asp
'*  版数            : 001
'*  機能概要        : fraHed部
'*  備考            :
'*  更新履歴        : 2006/09/20 Ver 6.9.20 SQL書き換え版  by T.Yoshimura
'*  　　　　　　　　: Rev 11.6.20 引継項目に営業所CDを追加 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<title>企業検索</title>
</head>

<%
	
	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
%>

<body bgcolor="papayawhip">
	<FORM action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&hidEigyoCd=<%=Request.QueryString("hidEigyoCd")%>" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value="0">
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="240px" height="20px" align="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<TR bgcolor="<% = SUBWIN_TABLE_TITLE %>">
		<TD ALIGN="center"><FONT color="white">企業選択</FONT></TD>
	</TR>
	</TABLE>
	
	<table WIDTH="240px" height="20px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	 bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>" >
			<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件
		</td>
	</tr>
	<TR>
		<TD NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<FONT color="white">コード</FONT>
		</TD>
		<TD NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<INPUT type="text" name="txtFrom" maxlength="8" style="HEIGHT:22px; WIDTH:63px ;text-align:right">
			～
			<INPUT type="text" name="txtTo" maxlength="8" style="HEIGHT:22px; WIDTH:63px ;text-align:right">
		</td>
	</tr>
	<tr>
		<TD NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<FONT color="white">名称</FONT>
		</TD>
		<TD NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
		</td>
	</tr>
	</table>
	</form>
</body>
</html>
<%
end sub
%>
