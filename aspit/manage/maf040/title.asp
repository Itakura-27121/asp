<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: title.asp
'*  版数			: 001
'*  機能概要		: ﾀｲﾄﾙ表示
'*  備考			:
'*  更新履歴		: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
</script>
</head>


<body onload="asSetKensu();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<tr>
		<td NOWRAP width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="../Maf040/images/programsentakum_title.gif" WIDTH="200" HEIGHT="40">
		</td>
	</tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="100px">
			<% = Session("LogonID") %></td></tr>

<!--	<TR>		<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px NOWRAP>			<font color="white">企業名</font>		</TD>		<TD bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px NOWRAP>			<% = Session("wk_ComName") %>		</TD>		<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width=45px height=12px NOWRAP>			<font color="white">店舗名</font>		</TD>		<TD bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px NOWRAP>			<% = Session("wk_BrcName") %>		</TD>	</TR>-->
	<form name="frmList" target="fraList" action="list.asp" method="post">
		<input type="hidden" name="hidKensakuHoukou" value="">
		<input type="hidden" name="selHyoujiKensuList">
	</form>		
	<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
		<input type="hidden" name="selHyoujiKensuList">
	</form>		

	</table>
</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
		}
		
	frmList.selHyoujiKensuList.value=apintKensu;
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	frmList.submit();
	frmCommand.submit();
}
//-->
</script>
<%
	call csGetCookie
%>
</html>