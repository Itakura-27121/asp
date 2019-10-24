<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/11 Ver 001 版数を001とする  by にしむら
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

var Win;
//予算実績表(日別)へのｳｲﾝﾄﾞｳの制御 & 項目の送信
function asOpenWin(xVal1,xVal2,xVal3)
{
    Win = window.open("../gar180/default_input.asp?hidTenpoCd=" + xVal1 + "&hidTenpoNm=" + xVal2 + "&hidNendo=" + xVal3 + "&hidPhase=1", 
		"SecondWin", 
		"toolbar=no,width=775,height=480,location=no,directories=no,status=no,menubar=no,scrollbars=no,resizable=yes");
	Win.moveTo(0,0);
}
-->	
</script>
</head>
<body>
 
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/gar210.gif" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = SELL_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td></tr>
<tr>

	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font></td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Request("hidTenpoNm") %></td></tr>
</table>

</body>
</html>