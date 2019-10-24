<%@ Language=VBScript %><% Option Explicit %>

<!-- Revision : 1.2.0 2002/05/10 -->

<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/02/05 Ver 001 版数を001とする  by にしむら
'*  　　　　		 : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  　　　　		 : 2002/05/10 Rev 1.2.0 対象期間の範囲チェックを行わない  by 中本
'*  更新履歴　　　: 2002/05/10 Ver 002 検索部の画面調節  by 宮城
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
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>予約一覧表(部屋別)</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "GIR130"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	%>	
	<frameset cols="*" rows="124px,*" frameborder="YES" border="1" framespacing="1" >
	<frameset cols="*,420px,110px" rows="*" frameborder="YES" border="1" framespacing="1" >
		<frame name="title" src="title.asp" target="main" scrolling="no"  marginheight="5px" marginwidth="5px">
		<frame name="list" src="list.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="5px">
		<frame name="command" src="command.asp" target="main" scrolling="no" marginheight="15px" marginwidth="5px">
	</frameset>
		<frame name="main" src="../null.asp" scrolling="auto">
	</frameset>
	
	<noframes>
	<body bgColor=Silver>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
	</noframes>
	
	</html>
<%end sub%>