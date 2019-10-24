<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2007/12/05 Rev7.12.10 新規作成 by 安倍
'*  更新履歴      : 2010/04/05 Rev10.4.5  SVF対応 by yumiyama
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision 10.4.5 -->
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>シフト表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "GER160"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction("GER160")
%>
	<frameset cols="*" rows="170px,*" frameborder="YES" border="1" framespacing="1" >
	<frameset cols="*,460px,110px" rows="*" frameborder="YES" border="1" framespacing="1" >
		<frame name="title" src="title.asp" target="main" scrolling="no"  marginheight="5px" marginwidth="5px">
		<frame name="list" src="list.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp" target="main" scrolling="no" marginheight="15px" marginwidth="5px">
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

