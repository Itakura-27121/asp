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
'*  更新履歴　　　: 2001/01/12 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2003/12/12 Ver 002 発注入力の統合  by 山村
'*  更新履歴      : 2007/05/31 Ver 7.5.30 発注入力摘要文言追加対応  by 飯塚
'*                : Rev 13.2.25 適正在庫自動発注対応  by tamura
'************************************************************************
%>	
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
var KakuninFlg = false;		//確認用フラグ(明細フレーム)
history.forward();	//ブラウザの戻るボタンを無効化
function ajVisible(){
	//document.all.idDay.style.visibility = "hidden";setTimeout("ajHidden()",500);
}
function ajHidden(){
	//document.all.idDay.style.visibility = "visible";setTimeout("ajVisible()",500);
}

var subWin;
function asOpenWin(xWkTime,xShokuCd){
var apstrURL;
	apstrURL="../ghf270/update.asp?hidSakuseiDate=" + xWkTime + "&hidSyokuzaiCd=" + xShokuCd + "&hidTable=WH_発注入力更新"
	asWindowClose();
	subWin = window.open(apstrURL,'winTekiyoMongon','Width=850,Height=400,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes');
	subWin.moveTo(0,0);
}
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//-->
</script>
</head>

<body onload="ajVisible();" onunload="asWindowClose();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr HEIGHT="45px">
		<td NOWRAP valign="top">
		<!--タイトル画像-->
		<%	if Request("hidDispPhase")="2" then	%>
			<img SRC="images/syokuzaibetsuhacchunyuryoku_title.gif" WIDTH="180" HEIGHT="40">
		<%	else	%>
			<img SRC="images/hachunyuryoku_title.gif" WIDTH="180" HEIGHT="40">
		<%	end if	%>
		</td>
		<td NOWRAP WIDTH="190" align="center">
		<div id="HacchuHyoji"></div></td></tr>
	</table>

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
		<td bgcolor="<% = ORDER_TABLE_TITLE %>"NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
	</table>
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1" width="100%">
	<tr>
		<td NOWRAP valign="top" width="100px">発注入力日：</td>
		<td NOWRAP valign="top"><font color="red"><b id="idDay"></b></font></td>
	</tr>
	</table>
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1" width="100%">	
	<tr>
		<td NOWRAP valign="top" width="500px"><font color="red">※発注日は発注締が行われた日になります</font></td>
	</tr>
	</table>
</body>
</html>
