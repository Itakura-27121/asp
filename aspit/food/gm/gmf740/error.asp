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
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/07 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>

<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center>
		<%
		select case Request("errorCd")
		case "1"
		'データなし
			%>
			<font color="red"><strong>店舗マスタが登録されていません</strong></font>
			<%
		case "2"
		'データなし
			%>
			<font color="red"><strong>発注分類マスタが登録されていません</strong></font>
			<%
		case "3"
		'データなし
			%>
			<font color="red"><strong>業態発注分類マスタが登録されていません</strong></font>
			<%
		case "4"
		'データなし
			%>
			<font color="red"><strong>企業仕入先マスタが登録されていません</strong></font>
			<%
		case "5"
		'データなし
			%>
			<font color="red"><strong>業態マスタが登録されていません</strong></font>
			<%
		case "99"
		'データベースエラー処理
			%>
			<font color="red"><strong>処理がタイムアウトになりました<BR>時間をおいて再度実行してください</strong></font>
			<%
		case else
			%>
			<font color="red"><strong><%=Request("errorCd")%></strong></font>
			<%
		end select
		%>
		<p>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
		</form>
		</center></td></tr></table>
</body>

</html>