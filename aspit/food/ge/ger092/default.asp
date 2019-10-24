<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2010/04/06 Rev 10.4.6 新規作成  by tamura
'*          　    : 
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision 10.4.6 -->
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>月間シフト人件費率表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "GER092"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	call csCheckUseFunction(SESSION("PROCID"))
	%>	
	<frameset cols="*" rows="218px,*" frameborder="YES" border="1" framespacing="1" >
	<frameset cols="*,420px,110px" rows="*" frameborder="YES" border="1" framespacing="1" >
		<frame name="fraTitle" src="../ger090/title.asp" target="main" scrolling="no"  marginheight="5px" marginwidth="5px">
		<frame name="fraList" src="../ger090/list.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../ger090/command.asp" target="main" scrolling="no" marginheight="15px" marginwidth="5px">
	</frameset>
		<frame name="main" src="../null.asp" scrolling="no">
	</frameset>
	
	<noframes>
	<body bgColor=Silver>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
	</noframes>
	
	</html>
<%end sub%>