<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : title_koguchi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/11 Ver 001 版数を001とする  by 高木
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
		apintKensu=10;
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
<body>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 ALIGN="left">
	<TR>
		<TD NOWRAP width=175px valign=top>
		<!--タイトル画像-->
		<img SRC="images/koguchi_title.gif" WIDTH="170" HEIGHT="40">
		</TD>
	</TR>
		<form name="frmList" target="fraList" action="list_koguchi.asp" method="post">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selHyoujiKensuList"></form>		
	</TABLE>
</body>
</html>