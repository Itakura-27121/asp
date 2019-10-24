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
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/03/09 Ver 001 ?A???d001?A?・?e  by ?c??
'*  　　　　　　　: Rev 11.7.20 Session("wk_ComType")型違いによるバグ修正 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<script language="JavaScript">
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

<%
	call csGetCookie
%>

<body onload="asSetKensu();">
<table border="0" cellspacing="0" cellpadding="0" align="left">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/hachubunruim_title.gif" WIDTH="170" HEIGHT="40"> 
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>&nbsp;
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_ComName") %>&nbsp;
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
<%	if Cstr(Session("wk_Comtype"))="2" then	%>
			<font color="white">営業所名</font>
<%	else	%>
			<font color="white">店舗名</font>
<%	end if	%>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_BrcName") %>&nbsp;
	</td>
</tr>
	<form name="frmList" target="fraList" action="list.asp" method="post">
<%	if Cstr(Session("wk_ComType"))="4" then	%>
		<input type="hidden" name="hidKensakuHoukou" value="0">
<%	end if	%>
		<input type="hidden" name="selHyoujiKensuList">
	</form>		
	<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
		<input type="hidden" name="selHyoujiKensuList">
	</form>		


</table>

</body>
</html>
