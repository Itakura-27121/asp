<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.10.29 -->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/18 Rev 8.12.18 新規作成  by T.Yamamura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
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
	<title>勤怠取込エラーリスト</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "GBF190"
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
	<frameset rows="180px,*" cols="*">
	<frameset cols="*,650px,120px" cols="*">
		<frame name="fraTitle" src="title.asp" target="fraMeisai" scrolling="no" marginheight="10px" marginwidth="2px">
		<frame name="fraList" src="list.asp" target="fraMeisai" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp" target="fraMeisai" scrolling="auto" marginheight="5px" marginwidth="10px">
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
