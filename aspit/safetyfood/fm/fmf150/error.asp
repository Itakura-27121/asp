<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 該当データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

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
	<font color="red"><strong>業態マスタに必要なデータがありませんでした<br></strong></font>
	<%
case "1"
	%>
	<font color="red"><strong>店舗マスタに必要なデータがありませんでした<br></strong></font>
	<%
case "3"
	%>
	<font color="red"><strong>検索データはありませんでした<br></strong></font>
	<%	
case "4"
	%>
	<font color="red"><strong>ユーザによりデータが削除されています<br>検索をやり直してください</strong></font>
	<%
case "5"
	%>
	<font color="red"><strong>ﾒﾆｭｰｸﾞﾙｰﾌﾟが設定されていません<br></strong></font>
	<%
case "6"
	%>
	<font color="red"><strong>ﾒﾆｭｰ部門が設定されていません<br></strong></font>
	<%
case "7"
	%>
	<font color="red"><strong>業態マスタまたは店舗マスタに必要なデータがありませんでした<br></strong></font>
	<%
case "8"
	%>
	<font color="red"><strong>企業仕入先マスタに必要なデータがありませんでした<br></strong></font>
	<%
case "9"
	%>
	<font color="red"><strong>大分類マスタに必要なデータがありませんでした<br></strong></font>
	<%
case "99"
'DBエラー処理
	%>
	<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
	<%
end select
%>
<% if cint(request("Phase"))=0 then	%>
<p>
<form action="../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1">
</form>
</center>
</td></tr></table>
</body>
</html>
<% else	%>
<INPUT type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 100px" id=bunnton1 name=btnClose onclick="top.window.close();">
<% end if	%>