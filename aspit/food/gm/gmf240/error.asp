<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　: 食材地区マスタ(gmf230)の99%コピー
'*  更新履歴　　　: 2001/03/08 Ver 001 版数を001とする  by 志藤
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
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>

<%
select case Request("errorCd")
case "96"
	%>
	<font color="red" size="4"><strong>食材データを取得できませんでした<br></strong></font>
	<%
case "97"
	%>
	<font color="red" size="4"><strong>表示データを取得できませんでした<br></strong></font>
	<%
case "98"
'マスタにデータが存在しない
	%>
	<font color="red" size="4"><strong>マスタデータが削除されているので<br>処理できませんでした<br></strong></font>
	<%
case "99"
'データベースエラー処理
	%>
	<font color="red" size="4"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください<br></strong></font>
	<%
end select
%>
<p>
<INPUT type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 100px" onclick="WindowClose();" id=button1 name=button1>
</center>
</td></tr></table>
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