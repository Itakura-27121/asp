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
'*  ファイル名　　: error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 該当データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/28 Ver 001 版数を001とする  by 田代
'*				  : 2010/02/25 Ver 002 ｼﾞｰ/ｻﾞｰ/SVR機能追加 by 鈴木
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>
<html>
<head>
</head>
<body>
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center"><td nowrap align="center">
<%Select case Request("errorCd")%>
	<%Case "0"%>
	<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
	<%Case "1"%>
	<font color="red"><strong>部門マスタに必要なデータが存在しませんでした<br></strong></font>
	<%Case "2"%>
	<font color="red"><strong>在庫基本マスタに必要なデータが存在しませんでした<br></strong></font>
	<%Case "10"%>
	<font color="red"><strong>企業マスタに必要なデータが存在しませんでした<br></strong></font>
	<%Case "99"%>
	<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください<br></strong></font>
<%End Select%>
<p>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1">
</form>
</td></tr>
</table>
</center>
</body>
</html>

