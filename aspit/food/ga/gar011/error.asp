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
'*  ファイル名　	: error.asp
'*  版数　　　　	: 001
'*  機能概要　　	: ｴﾗｰ時
'*  備考　　　　	:
'*  更新履歴　　	: 2004/05/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<title>該当データなしまたはDBエラー</title>
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<body>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
	<center>
<%
select case Request("errorCd")
case 10
	xMsg="店舗マスタに必要なデータが存在しませんでした"
case 20
	xMsg="企業マスタに必要なデータが存在しませんでした"
case else
'DBエラー処理
	xMsg="処理がタイムアウトになりました</br>時間をおいて再度実行してください"
end select
%>
		<font color="red"><strong><%=xMsg%><br></strong></font>
	<p>
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1">
	</form>
	</center>
	</td></tr></table>
</body>
</html>

