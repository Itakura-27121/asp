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
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/17 Ver 001 版数を001とする  by 山村
'*                : 2007/07/19 Rev 7.7.10 「発注日」を「発注入力日」に変更 by 安倍
'************************************************************************
%>	
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

function ajVisible(){
	//document.all.idDay.style.visibility = "hidden";setTimeout("ajHidden()",500);
}
function ajHidden(){
	//document.all.idDay.style.visibility = "visible";setTimeout("ajVisible()",500);
}
//-->
</script>
</head>
<body onload="ajVisible();">
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1" width="100%">
	<form action="#" method="POST" name="frmKensaku" target="_self">
	<tr HEIGHT="45px">
		<td NOWRAP valign="top" WIDTH="180px">
		<!--タイトル画像-->
			<img SRC="images/ghf170.gif"  HEIGHT="40"><br>
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" width="100%">
		<td NOWRAP valign="top" width="80px">発注入力日：</td>
		<td NOWRAP valign="top"><font color="red"><b id="idDay"></b></font></td></tr></table>		
	</td>
		<td NOWRAP WIDTH="190px" align="left" valign="top" rowspan="2">
			<!--ログイン情報-->
			<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" nowrap>
					<font color="white">USER</font>	</td>
				<td colspan="3" NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>">
					<% = Session("LogonID") %></td></tr>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP>
					<font color="white">企業名</font></td>
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<% = Session("wk_ComName") %></td></tr>
			<tr height="20px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP>
					<font color="white">店舗名</font></td>
				<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
					<% = Session("wk_BrcName") %></td></tr>
				<input type="hidden" name="selTenpo">
				<input type="hidden" name="selBumon">
				<input type="hidden" name="hidrdoDate">
				<input type="hidden" name="hidBaseDay">
				<input type="hidden" name="hidUpdFlg" value="0">
			</table>
		</td>
		<td NOWRAP WIDTH="*" align="right" valign="top" id="idInputJoken">
		</td></tr>
	</form>
	</table>

	
</body>
</html>
