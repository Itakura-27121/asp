<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/09/08 新規作成 by Seike
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加
'*　　　　　　　　:                        ｽﾀｲﾙｼｰﾄはmeisai.aspと同様に ｴﾗｰ時はﾄｯﾌﾟに戻るように  by 神田
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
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
<%Select Case Cstr(Trim(Session("LogonDevice")))%>
<%Case G_CON_IPAD,G_CON_IPHONE%>
	<font color="red" style="font-size:15pt;"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
	<p>
	<!--ﾄｯﾌﾟ画面に戻る-->
	<form action="../../<%= PORTAL_TOP_URL%>" method="POST" name="frmMenu" target="_parent">
		<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" width="160px" height="60px" id=image1 name=image1>
	</form>
<%Case Else%>
	<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
	<p>
	<!--ﾄｯﾌﾟ画面に戻る-->
	<form action="../../<%= PORTAL_TOP_URL%>" method="POST" name="frmMenu" target="_parent">
		<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" width="85" id=image1 name=image1>
	</form>
<%End Select%>
</center>
</td></tr>
</table>
</body>
</html>