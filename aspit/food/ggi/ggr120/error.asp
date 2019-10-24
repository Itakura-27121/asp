<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　	 : 2002/01/10 Ver 001 版数を001とする  by 高松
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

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
select case cint(Request("errorCd"))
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
	<font color="red"><strong>部門マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 4
	%>
	<font color="red"><strong>在庫基本マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 5
	%>
	<font color="red"><strong>食材大分類マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 6
	%>
	<font color="red"><strong>食材中分類マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 7
	%>
	<font color="red"><strong>企業マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case SQL_DATA_NONE
	%>
	<font color="red"><strong>検索データがありませんでした<br></strong></font>
	<%
case else
'データベースエラー処理
	%>
	<font color="red"><strong>処理がタイムアウトになりました。<br>時間をおいて再度実行してください<br></strong></font>
	<%
end select
%>
<p>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
</html>