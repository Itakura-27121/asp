<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 該当データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/15 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

	Dim	apstrMsg	'ｴﾗｰﾒｯｾｰｼﾞ内容

%>

<!--#INCLUDE FILE="../../../common/include.asp"-->

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">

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
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
	<%
	
	select case Request("errorCd")
	case "0"
		apstrMsg = "メニュー部門マスタに必要なデータが存在しませんでした"
	case "1"
		apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
	case "99"
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	%>

	<font color="red"><strong><%=apstrMsg%><br></strong></font>
	<p>
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	<INPUT type=button value=閉じる name=btnClose style="HEIGHT: 25px; WIDTH: 70px"
	onclick="parent.close()">
	</td></tr></table>
	</center>
</body>
</html>

