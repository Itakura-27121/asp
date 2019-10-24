<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 志藤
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>

<%
select case Request("errorCd")
case "96"
	%>
	<font color="red" ><strong>データの取得に失敗しました<br></strong></font>
	<%
case "97"
	%>
	<font color="red" ><strong>ワークテーブル使用時にエラーが起こりました<br></strong></font>
	<%
case "98"
'マスタにデータが存在しない
	%>
	<font color="red" ><strong>マスタデータが削除されているので<br>処理できませんでした<br></strong></font>
	<%
case "99"
'データベースエラー処理
	%>
	<font color="red" ><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
	<%
end select
%>
<p>
<!--ﾒﾆｭｰ画面に戻る-->
<INPUT type="button" value="閉じる" onclick=afWindowClose(); style="HEIGHT: 25px; WIDTH: 100px">
</center>
</td></tr></table>
</body>
<SCRIPT Language="JavaScript">
<!--
//ウインドウを閉じる
function afWindowClose()
{
	top.window.close();
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</html>