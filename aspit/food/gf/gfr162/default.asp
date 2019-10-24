<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: FCｻﾞｰ機能
'*  備考		: 
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<html>
<!-- Revision 10.3.26 -->
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>小口現金出納帳</title>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<%
	SESSION("PROCID") = "GFR162"
	
	'セッションの値設定
	Call cfSessionSet
	
	'メイン
	Call asMain
	
Sub asMain()
		
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 画面表示制御対象チェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="168px,*" frameborder="YES" border="1" framespacing="1" cols="*">
<frameset cols="*,445px,120px" frameborder="YES" border="1" framespacing="1" rows="*">
	<frame name="fraTitle" src="../gfr160/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	<frame name="fraCommand" src="../gfr160/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
</frameset>
	<frame name="fraMeisai" src="../null.asp" scrolling="no">
</frameset>
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
</body>
</noframes>
</html>
<%End Sub%>
