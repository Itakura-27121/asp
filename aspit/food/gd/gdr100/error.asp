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
'*  更新履歴　　　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
		<%Select Case Request("errorCd")%>
			<%Case "1"%>
			<font color="red"><strong>企業仕入先マスタに必要なデータが存在しませんでした<br></strong></font>
			<%Case "2"%>
			<font color="red"><strong>店舗マスタ関連に必要なデータが存在しませんでした<br></strong></font>
			<%Case "99"%>
			<font color="red"><strong>処理がタイムアウトになりました</br>時間をおいて再度実行してください</strong></font>
		<%End Select%>
		<p>
		</center>
	</td>
</tr>
</table>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	<input type="submit" value="ﾒﾆｭｰに戻る" style="height:25px; width:100px;">
</form>
</body>
</html>