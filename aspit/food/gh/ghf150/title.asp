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
'*  機能概要　　　: 指定発注締処理のタイトル画面作成
'*  備考　　　　　:
'*  更新履歴　　　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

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
//-->
</script>

</head>
<% 	call csGetCookie %>
<body onload="asSetKensu();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<tr>
		<td NOWRAP width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/ghf150.gif">
		</td>
	</tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="12px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px"  NOWRAP>
			<font color="white">USER</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="220px" NOWRAP>
			<% = Session("LogonID") %></td></tr>
	</table>

	<form name="frmList" target="fraList" action="list.asp" method="post">
		<input type="hidden" name="hidKensakuHoukou" value=0>
		<input type="hidden" name="selHyoujiKensuList"></form>		
	<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
		<input type="hidden" name="selHyoujiKensuList"></form>		

</body>
</html>