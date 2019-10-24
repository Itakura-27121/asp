<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : errDisp.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラーを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/01 Ver 001 版数を001とする  by 白石
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim xMsg

select case cstr(Request("apstrMsg"))
case "0"
	xMsg = "サーバー格納先フォルダが登録してありません。"
case "1"
	xMsg = "只今サーバーが込み合っています。しばらくしてからもう一度行ってください。"
end select
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>エラー画面</title>
</head>

<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
<center><font color="red"><% =xMsg %></font>
<p>
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form></center>
</td></tr></table>

</body>
</html>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
