<%@ Language=VBScript %><% Option Explicit %>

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
'*  更新履歴　　	: 2001/05/08 Ver 001 版数を001とする  by 山村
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
var subWin;
//windowｵｰﾌﾟﾝ
function asOpenWin(aplngID,apstrCd){
var apstrURL;
	
	apstrURL="default.asp?hidPhase=1&hidID=" + aplngID + "&oldSyokuzaiCd=" + apstrCd
	asWindowClose();
	subWin = window.open(apstrURL,'winMeisai','Width=789,Height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes');
}
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
function asListSubmit()
{
	parent.fraList.frmChgPage.hidKousinFlg.value=0;
	parent.fraList.frmChgPage.action="list.asp"
	parent.fraList.frmChgPage.submit();
}
//-->
</script>

<body  onunload="asWindowClose();">
<%
	if Request("hidCommandPhase")<>"3" then
%>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP valign="top">
		<!--タイトル画像-->
		<img SRC="images/gyosyasyokuzaiichiranm_title.gif" WIDTH="170" HEIGHT="40" onclick="asListSubmit();">
		</td>
	</tr>
	</table>

	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %>
		</td>
	</tr>

	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	</table>
<%
	else
%>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<tr>
		<td NOWRAP width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="images/gyosyakigyosyokuzaim_title.gif"  HEIGHT="40"></td>
	</tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>
			<% =  Session("wk_ComName") %></td>
	</tr>
	</table>
<%
	end if
%>
</body>
</html>