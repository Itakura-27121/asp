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
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'*  更新履歴　　　: 2010/11/15 Ver 002 配送店舗を絞り込んだ場合のバグ修正  by 山村
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*                : Rev 22.6.15　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
%>

<html>
<!-- Rev 22.6.15 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>DL用ローカルPG配置</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GZF030"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="170px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="250px,*,100px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(左上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索条件部分のファイル指定(中上)-->
			<frame name="fraHed" scrolling="no" src="hed.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(右上)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(右)-->
		<frame name="fraBody" scrolling="auto" src="body.asp" marginheight=5px marginwidth=5px>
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

