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
'*  ファイル名　: error.asp
'*  版数　　　　: 001
'*  機能概要　　: エラー画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<%
Dim xErrorMessage

	Select Case Cstr(Request("errorCd"))
		Case "1"
			xErrorMessage = "取引設定データが存在しませんでした"
		Case "2"
			xErrorMessage = "取引設定データが存在しませんでした"
		Case ""
			xErrorMessage = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select
%>
<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><%= xErrorMessage %></strong></font>
			<br>
			<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1">
			</form>
		</td>
	</tr>
	</table>
	</center>
</body>
</html>
