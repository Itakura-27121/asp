<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="<% = GD_StyleSheet %>">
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

	<FORM action="sub_search_body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
			
	<table WIDTH="100%" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = GD_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = GD_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = GD_TABLE_BORDERCOLORLIGHT %> align="center">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor=<% = GD_TABLE_TITLE %> >
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = GD_TABLE_FIELD %>" >
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件
			</td>
		</tr>
		<%
		if Request.QueryString("selKigyo") = "" or Request.QueryString("selKigyo") = "0" then 
		%>
		<tr>					
			<td NOWRAP WIDTH="65px" bgcolor=<% = GD_TABLE_TITLE %> >
				<font color="white">表示区分</font>
			</td>
			<td NOWRAP bgcolor="<% = GD_TABLE_FIELD %>" >
				<input type="radio" name="rdoMeisaiFlg" onclick="hidKbnFlg.value =0;">すべて
				<input type="radio" name="rdoMeisaiFlg" onclick="hidKbnFlg.value =3;" checked>企業
				<input type="radio" name="rdoMeisaiFlg" onclick="hidKbnFlg.value =2;">仕入先
				<input type="radio" name="rdoMeisaiFlg" onclick="hidKbnFlg.value =6;">メーカー
				<input type="hidden" name="hidKbnFlg" value="3">
			</td>			
		</tr>
		<%
		else
		%>
		<input type="hidden" name="hidKbnFlg" value="3">
		<%
		end if
		%>
		

		
		<tr>
		<TD align="center" bgcolor=<% = GD_TABLE_TITLE %> colspan="2">
				<FONT color=white>絞込検索</FONT>
			</TD>		
		</tr>		
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = GD_TABLE_TITLE %>>
				<FONT color=white>コード</FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = GD_TABLE_FIELD %>>
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = GD_TABLE_TITLE %>><FONT color=white>名称</FONT></TD>
			<TD NOWRAP bgcolor=<% = GD_TABLE_FIELD %> align="center">
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 220px">＊
			</TD>
		</TR>
	</TABLE>
	</FORM>
	</BODY>
	</HTML>
<%
end sub
%>
