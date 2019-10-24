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
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
%>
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
	function asSetKensu() {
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
<%	call csGetCookie	%>

	<body onload="asSetKensu();">
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" ALIGN="left">
			<tr><td NOWRAP width="175px" valign="top">
				<!--タイトル画像-->
				<img SRC="images/gmff40.gif" WIDTH="170" HEIGHT="40"></td></tr>
		</table>
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1"
				bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
				bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
					<font color="white">USER</font></td>
				<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
					<% = Session("LogonID") %></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
					<font color="white">企業名</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_ComName") %></td>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
					<font color="white">店舗名</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_BrcName") %></td></tr>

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
		</table>
	</body>
</html>

