<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../food/common/include.asp"-->

<HTML>
<HEAD>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="ss_subwin.css">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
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

	<FORM action="body_kigyo.asp?selKigyo=<%=Session("ComCD")%>" method="post" name="frmSearch" target="fraBodyK">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="240px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=black 
		bordercolordark=gray 
		bordercolorlight=dimgray  align="center">
		<TR bgcolor=tomato>
			<TD ALIGN="center"><FONT color=white>企業選択</FONT></TD>
		</TR>
	</TABLE>
			
	<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=black 
		bordercolordark=gray 
		bordercolorlight=dimgray align="center">
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=tomato>
				<FONT color=white>コード</FONT>
			</TD>
			<TD NOWRAP bgcolor=lemonchiffon >
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=tomato><FONT color=white>名称</FONT></TD>
			<TD NOWRAP bgcolor=lemonchiffon >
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
