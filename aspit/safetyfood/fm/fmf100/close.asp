<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : close.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ハンドラを失った画面を消去する。
'*  備考　　　　　: 複数ウィンドウを開く際に使用
'*  更新履歴　	  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<base target="_top">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//閉じる
function afclose()
{
	top.window.close();
}

-->
</script>
</head>
	<%'■すぐに閉じる■%>
	<body onload="afclose()">
	</body>
</html>