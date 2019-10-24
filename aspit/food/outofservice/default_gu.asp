<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default_gu.asp
'*  版数　　　　　: 001
'*  機能概要　　　: レスポンス悪化時用のごめんなさい画面
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.2.1 新規作成 by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

%>
<!--#INCLUDE FILE="../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


-->
</script>
<style type="text/css">
<!--
BODY
{
    background-attachment: fixed;
    font-family: 'ＭＳ Ｐゴシック';
    font-size: 10pt
}

TABLE.MAINTABLE
{
	height: 100px;
	width: 600px;
}

IMG.LOGO
{
	height: 197px;
	width: 387px;
}

IMG.TITLE
{
	height: 17px;
	width: 112px;
}

IMG.BUTTON
{
	height: 60px;
	width: 61px;
}

FONT
{
	font-size: 9pt;
}

FONT.MAINTENANCE
{
	font-size: 12pt;
	color: #FF0000;
}

FONT.ERROR
{
	color: #FF0000;
}

INPUT
{
	//font-size: 10pt;
	ime-mode: disabled;
}

-->
</style>
</head>
<body bgcolor="aliceblue">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr>
	<td align="center">
		<font class="maintenance"><b>ただ今アクセスが集中しております。<br><br>ご迷惑をお掛けし大変申し訳ございません。<br><br>ご利用の機能は２／１（金）１８:００頃より再開予定となります。</b></font>
	</td>
	</tr>
	<tr>
	<td width="50%" align="center" valign>
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	<input type="submit" value="メニューへ戻る" class="btn">
	</form>
	</td>
	</tr>
	</table>
	</td></tr>
	</table>

</body>
</html>

