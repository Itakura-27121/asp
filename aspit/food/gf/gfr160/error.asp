<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
		<%Select Case Trim(CStr(Request("errorCd")))%>
			<%Case "1"%>
			<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
			<%Case "2"%>
			<font color="red" ><strong>小口現金基本マスタに必要なデータが存在しませんでした<br></strong></font>
			<%Case "3"%>
			<font color="red"><strong>企業マスタに必要なデータが存在しませんでした<br></strong></font>
			<%Case "99"%>
			<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		<%End Select%>
		<p>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
			<input	 type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT:25px; WIDTH:100px">
		</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>
