<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	    : default.asp
'*  版数			: 001
'*  機能概要		: 初期画面を表示
'*  備考			: SVR版
'*  更新履歴		: 2010/04/13 Rev 10.4.13 SVF化対応、FCE･FCR･SVR対応　by 大庭
'*  　　　　　　　　: 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'************************************************************************
%>
<html>
<!-- Revision 11.4.26 -->
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>損益計算書（単月）</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GFR063"
	'メイン
	call asMain
	
Sub asMain()		

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	'ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	</head>
	
	<frameset rows="125px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,490px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="../gfr060/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="../gfr060/kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gfr060/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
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