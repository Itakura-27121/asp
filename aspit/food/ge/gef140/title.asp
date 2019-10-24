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
'*  機能概要　　　: タイトル表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
//待ち画面ウインドウ表示
var dialogWin;
function ShowWaitWindow(apIdx){
	dialogWin = showModelessDialog("wait.asp?hidPhase=" + apIdx,window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
}
function asWinClose()
{
	if (dialogWin==null){
		return true;
	}
	if (dialogWin.closed){
		return true;
	}else{
		dialogWin.close();
	}
}
-->
</script>
</head>

<body onunload="asWinClose();">
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/gef060.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
	
<tr>
	<td bgcolor="<% = GE_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" bgcolor="<% = GE_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = GE_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = GE_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_ComName") %>
	</td>
</tr>
	<tr>

		<td bgcolor="<% = GE_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GE_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
</table>

</body>
</html>