<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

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
select case Request("errorCd")
case "1"
	%>
	<font color="red"><strong>検索データはありませんでした<br></strong></font>
	<%
case "2"
	%>
	<font color="red"><strong>企業マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "3"
	%>
	<font color="red"><strong>業態マスタ、地区マスタ、店舗マスタに<br>必要なデータが存在しませんでした<br></strong></font>
	<%
case "4"
	%>
	<font color="red"><strong>地区マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "5"
	%>
	<font color="red"><strong>店舗マスタまたはSVR担当マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "6"
	%>
	<font color="red"><strong>ダウンロードパターンが存在しませんでした<br></strong></font>
	<%
case "7"
	%>
	<font color="red"><strong>店舗住所マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "99"
'データベースエラー処理
	%>
	<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
	<%
end select
%>
<p>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
</html>
