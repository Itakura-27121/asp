<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名		: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			: ｻﾞｰ機能
'*					: 2010/04/01 Ver 001 版数を001とする by oisi
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
	
<%
	SESSION("PROCID") = "gfr113"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<html>
	<!-- Revision 10.4.1 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>店舗別簡易損益表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
	
	<frameset rows="220px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,600px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="../gfr110/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="../gfr110/kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gfr110/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	</frameset>
		<frame name="fraMeisai" src="../null.asp" scrolling="no">
	</frameset>
	
	<noframes>
	<body>

	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>

	</body>
	</noframes>
	</html>
<%end sub%>
