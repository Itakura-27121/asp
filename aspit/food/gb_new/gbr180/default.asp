<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.5 -->

<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'*  更新履歴　	  : 2008/08/18 Rev 8.8.18 休憩時間表示対応 by大庭
'*  更新履歴　	  : 2010/02/16 Rev 10.2.16 帳票SVF化、SVR対応 by大庭
'*  　　　　	  : Rev 22.1.5 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 川上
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
	<title>タイムカード</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "GBR180"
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
	<frameset rows="198px,*" cols="*">
	<frameset cols="*,540px,118px" cols="*">
		<frame name="fraTitle" src="title.asp" target="fraMeisai" scrolling="no" marginheight="10px" marginwidth="2px">
		<frame name="fraList" src="list.asp" target="fraMeisai" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp" target="fraMeisai" scrolling="auto" marginheight="5px" marginwidth="10px">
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
