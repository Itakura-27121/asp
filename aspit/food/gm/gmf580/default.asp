<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/08/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
	
<%
	SESSION("PROCID") = "GMF580"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>祝祭日マスタ</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
	
	<frameset rows="96,*">
	<frameset cols="*,46%,28%">
		<frame name="header1" src="title.asp" target="main" scrolling="no" marginheight="15" marginwidth="25">
		<frame name="header2" src="list.asp" target="main" scrolling="no" marginheight="25" marginwidth="15">
		<frame name="header3" src="command.asp?gmCphase=5" target="main" scrolling="auto" marginheight="25" marginwidth="15">
	</frameset>
		<frame name="main" src="../null.asp" scrolling="auto">
	</frameset>
	
	<noframes>
	<body>

	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>

	</body>
	</noframes>
	</html>
<%end sub%>