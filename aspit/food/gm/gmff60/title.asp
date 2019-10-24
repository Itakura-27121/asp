<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴    　: 2009/02/12 Ver 001 版数を001とする  by 片平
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
var KakuninFlg = false;		//確認用フラグ(明細フレーム)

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

<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 ALIGN="left">
<TR>
	<TD NOWRAP width=175px valign=top>
	<!--タイトル画像-->
	<img SRC="images/gmff60.gif" WIDTH="170" HEIGHT="40">
	</TD>
</TR>
</TABLE>

<TABLE BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
<TR>
	<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
		<font color="white">USER</font>
	</TD>
	<TD colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px>
		<% = Session("LogonID") %>
	</TD>
</TR>

<TR>
	<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px NOWRAP>
		<font color="white">企業名</font>
	</TD>
	<TD bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px NOWRAP>
		<% = Session("WK_ComName") %>
	</TD>

	<TD bgcolor="<% = MASTER_TABLE_TITLE %>" width=45px height=12px NOWRAP>
		<font color="white">店舗名</font>
	</TD>
	<TD bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px NOWRAP>
		<% = Session("WK_BrcName") %>
	</TD>
</TR>
	<form name="frmList" target="fraList" action="list.asp" method="post">

<%		If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then %>
<%				' 本部ログイン時は検索画面をデフォルト表示	%>
				<input type="hidden" name="hidKensakuHoukou" value="0">
<%		Else %>
				<input type="hidden" name="hidKensakuHoukou" value="">
<%		End If %>

		
		<input type="hidden" name="selHyoujiKensuList">
	</form>		
	<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
		<input type="hidden" name="selHyoujiKensuList">
	</form>		

</TABLE>

</body>
</html>