<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : data_none.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 企業食材マスタ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/03/25 Ver 001 版数を001とする  by 山村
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>該当データなしまたはDBエラー</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center"><td>
		<center><font color="red" size="4"><%=Request("xMsg")%></font>
		<p>
		<form action="Javascript:window.close();" method="post" id="form1" name="frmNothing">
			<input type="submit" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="Nothing">
		</form>
		</center>
	</td></tr></table>
</body>
</html>
