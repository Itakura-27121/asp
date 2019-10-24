<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 該当データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/23 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>

<html>
<head>
<title>該当データなしまたはDBエラー</title>
</head>

<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center"><td nowrap align="center">
<center>
<%
select case Request("errorCd")
case "0"
	%>
	<font color="red" ><strong>売上客層別入力に必要なデータが存在しませんでした<br></strong></font>
	<%
case "1"
	%>
	<font color="red" ><strong>客層マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "2"
	%>
	<font color="red" ><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "3"
	%>
	<font color="red" ><strong>企業マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case "99"
'DBエラー処理
	%>
	<font color="red" ><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
	<%
end select
%>
<p>
		<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="post" id="form1" name="form1">
				<input type="submit" value="メニュー画面へ" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
			</form>
</center>
</td></tr></table>
</body>
</html>

