<%@ Language=VBScript %><% Option Explicit %>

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
'*  更新履歴　　　: 2001/07/13 Ver 001 版数を001とする  by 山村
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
	<tr align="center"><td NOWRAP align="center">
		<center>
			<font color="red"><strong><%=Request("hidMsg")%></strong></font>
		<p>
		<INPUT type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 100px" onclick="WindowClose();" id=button1 name=button1>
		</center></td></tr>
	</table>
</body>

<SCRIPT Language="JavaScript">
<!--
//閉じる
function WindowClose(){
	top.window.close();
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>

</html>