<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラーメッセージを表示
'*  備考　　　　　:
'*  更新履歴　    : 2008/03/12 Ver 8.3.12 新規作成 by 大庭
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
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<title>データベースエラー</title>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<%Select Case Request("errorCd")%>
	<%Case 1%>
	<font color="red"><strong>店舗マスタに必要な情報がありませんでした<br></strong></font>
	<%Case 2%>
	<font color="red"><strong>小口現金科目マスタにデータがありませんでした<br></strong></font>
	<%Case 3%>
	<font color="red"><strong>企業マスタに必要な情報がありませんでした<br></strong></font>
	<%Case Else%>
	<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
<%End Select%>
<p>
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<input type="submit" value="メニューに戻る" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
</form>
</center>
</td></tr></table>
</body>
</html>
