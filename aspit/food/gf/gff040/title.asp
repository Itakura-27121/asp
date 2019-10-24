
<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/12/10 Ver 001 ?A???d001?A?・?e  by ?a?J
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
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
		
	frmList.selKensu.value=apintKensu;

	frmList.submit();
}	
-->
</script>
<%
	call csGetCookie
%>

</head>

<body onload="asSetKensu();">
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/gff040.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	
	<tr>
		<td bgcolor="<% = GF_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" bgcolor="<% = GF_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = GF_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = GF_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	<tr>

		<td bgcolor="<% = GF_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GF_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %></td>
	</tr>
<form name="frmList" target="fraList" action="list.asp" method="post">
	<input type="hidden" name="selKensu">
</form>		
</table>

</body>
</html>