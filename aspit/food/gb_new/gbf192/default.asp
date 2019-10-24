<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

	<html>
	<!-- Revision 8.12.25 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>勤怠取込エラーリスト</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "GBF192"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>	
	<frameset rows="205px,*" cols="*">
	<frameset cols="*,635px,120px" cols="*">
		<frame name="fraTitle" src="../gbf190/title.asp" target="main" scrolling="no" marginheight="10px" marginwidth="2px">
		<frame name="fraList" src="list.asp" target="main" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gbf190/command.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="10px">
	</frameset>
		<frame name="fraMeisai" src="../null.asp" scrolling="auto">
	</frameset>
	
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
	</noframes>
	
	</html>
<%end sub%>