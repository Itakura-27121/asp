<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
'*  更新履歴      : 2008/06/24 Rev 8.6.24 仕入先絞込機能追加 by 大庭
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
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">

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
select case cstr(Request("errorCd"))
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
	<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "4"
	%>
	<font color="red"><strong>科目マスタに必要なデータが存在しませんでした<br></strong></font>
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
	<font color="red"><strong>企業仕入先マスタに必要な情報がありませんでした<br></strong></font>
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

