<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2000/02/23 Ver 001 ?A???d001?A??E?e  by ???{
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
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
-->
</script>

</head>
<% 	call csGetCookie %>
<body onload="asSetKensu();">

<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/gmfd50.gif" HEIGHT="40">
	</td>
</tr>
</table>

<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">USER</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="220px" NOWRAP>
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="220px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="220px" NOWRAP>
		<% = Session("WK_BrcName") %>
	</td>
</tr>

</table>

<form name="frmList" target="fraList" action="list.asp" method="post">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="selHyoujiKensuList">
</form>		
<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
	<input type="hidden" name="selHyoujiKensuList">
</form>		

</body>
</html>