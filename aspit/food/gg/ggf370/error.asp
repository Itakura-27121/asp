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
'*  ファイル名	: error.asp
'*  機能概要	: エラー画面を表示
'*  備考		:
'*  更新履歴	: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
%>

<html>

<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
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
		<font color="red"><strong>物流センターマスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "2"
	'データなし
		%>
		<font color="red"><strong>入出庫区分マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "3"
	'データなし
		%>
		<font color="red"><strong>仕入先データが存在しませんでした<br></strong></font>
		<%
	case "4"
	'データなし
		%>
		<font color="red"><strong>ロケーションマスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "5"
	'データなし
		%>
		<font color="red"><strong>大分類マスタに必要なデータが存在しませんでした<br></strong></font>
		<%
	case "6"
	'データなし
		%>
		<font color="red"><strong>移動先が存在しませんでした<br></strong></font>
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
	<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px">
	</form>
	</center>

	</td>
</tr>
</table>
</body>

</html>