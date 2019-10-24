<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: 初期画面を表示
'*  備考			: FCザー機能
'*  更新履歴		: 2010/05/17 Rev10.5.17 新規作成 by 宮本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
	
<html>
<!-- Revision 10.5.17 2010/05/17 -->
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>売上総利益報告書（店舗・週別）</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GFR102"
	'メイン
	call asMain
	
Sub asMain()		

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))

	%>
	</head>
	
	<frameset rows="150px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,450px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="../gfr100/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="kensaku.asp?hidPhase=0" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gfr100/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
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