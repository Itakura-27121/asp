<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　	 : 2001/10/22 Ver 001 版数を001とする  by 宮城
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
select case cint(Request("errorCd"))
case 1
	%>
	<font color="red" ><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 10
	%>
	<font color="red" ><strong>企業マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 11
	%>
	<font color="red" ><strong>元号マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
'20071031弥富Add_start
case 12
	%>
	<font color="red" ><strong>客層マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 13
	%>
	<font color="red" ><strong>エリアマスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 14
	%>
	<font color="red" ><strong>店舗住所マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 15
	%>
	<font color="red" ><strong>顧客分析個別設定マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
case 16
	%>
	<font color="red" ><strong>ﾕｰｻﾞｰ権限マスタに必要なデータが存在しませんでした<br></strong></font>
	<%
'20071031弥富Add_end
case SQL_DATA_NONE
	%>
	<font color="red" ><strong>検索データがありませんでした<br></strong></font>
	<%
case SQL_NG
'データベースエラー処理
	%>
	<font color="red" ><strong>処理がタイムアウトになりました<BR>時間をおいて再度実行してください</strong></font>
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