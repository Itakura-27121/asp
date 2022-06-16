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
'*  ファイル名    : default.asp
'*  機能概要      : 初期画面を表示
'*  備考          :
'*  更新履歴      : 2009/10/27 Ver 001 版数を001とする  by Seike
'*                : 2014/2/17 INSERT文の修正 by 鈴木
'*                : Rev 22.6.15　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************

	SESSION("PROCID") = "GMFG70"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
<!-- Rev 22.6.15 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>仕入先グルーピングマスタ</title>
<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
</SCRIPT>
</head>
<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<frameset rows="*,97px,75px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--検索部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
		<!--絞込条件部分のファイル指定(左中)-->
		<frame name="fraShiborikomi" scrolling="no" src="shiborikomi.asp" marginheight=5px marginwidth=5px>
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
	</frameset>
	<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(右上)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
		<!--明細部分のファイル指定(右)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
	</frameset>
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
	<%
end sub
%>