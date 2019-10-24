<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>

<%
select case ccur(Request("errorCd"))
case 1
	%>
	<font color="red"><strong>企業マスタより決算月・決算日を取得できませんでした<br></strong></font>
	<%
case 2
	%>
	<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 3
	%>
	<font color="red"><strong>地区マスタに必要なデータが存在しませんでした<br></strong></font>	
	<%
	
case 5
	%>
	<font color="red"><strong>売上分類マスタに必要なデータが存在しませんでした<br></strong></font>	
	<%
	
case SQL_DATA_NONE
	%>
	<font color="red"><strong>検索データがありませんでした<br></strong></font>
	<%
case SQL_NG
'データベースエラー処理
	%>
	<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
	<%
end select
%>
<p>
<!--ﾒﾆｭｰ画面に戻る-->
<!--
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
-->
</center>
</td></tr></table>
</body>
</html>