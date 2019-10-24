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
'*  ファイル名　	: title.asp
'*  版数　　　　	: 001
'*  機能概要　　	: ﾀｲﾄﾙ部表示
'*  備考　　　　	:
'*  更新履歴　　	: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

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

<%
	call csGetCookie
%>
<body onload="asSetKensu();">
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/uriageticket_title.gif" WIDTH="170" HEIGHT="40">
		</td>
	</tr>
	</table>

	<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="100px">
			<% = Session("LogonID") %></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>
			<% =  Session("wk_ComName") %></td>
	</tr>

<!--	<tr>		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>			<font color="white">企業名</font>		</td>		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>			<% = Session("wk_ComName") %>		</td>		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=45px height=12px nowrap>			<font color="white">店舗名</font>		</td>		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>			<% = Session("wk_BrcName") %>		</td>	</tr>-->
		<form name="frmList" target="fraList" action="list.asp" method="post">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selHyoujiKensuList"></form>		
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
			<input type="hidden" name="selHyoujiKensuList"></form></tr>

	</table>

</body>
</html>