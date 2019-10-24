<%@ Language=VBScript %>
<% Option Explicit %>
<!-- error.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : error.asp
'*  機能概要    : エラー画面表示asp
'*  備考        : ヘルプデスク情報なし、またはDBエラー時に表示する
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.1.26  iPad/iPhone対応 by 神田
'************************************************************************
%>
<html>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=500px;">
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
<head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<title>エラー画面</title>
<style type="text/css">
<!-- 
    td {font-size:10pt;}
    body{background-color:silver}
-->
</style>
</head>

<body bgcolor="silver">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center"><td nowrap align="center">
<center>
<%
Dim xMessage

select case trim(request("errorCd"))
case "1"
    xMessage = "ヘルプデスクマスタが登録されていません"
    
case "99"
'DBエラー処理
    xMessage = "エラーが発生しました。再度ログオンしてください"
end select
%>
<font color="white"><strong><%=xMessage%><br></strong></font>
<p>
<form action="../portal/logincheck.asp?job=3" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ログオフ" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
</html>

