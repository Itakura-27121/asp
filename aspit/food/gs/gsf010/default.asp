<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.1.6 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: default.asp
'*	機能概要	: 初期画面を表示
'*	備考		:
'*	更新履歴	: 2000/01/17 Ver 001 版数を001とする  by 中本
'*				: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				: 2010/08/11 Rev 10.8.11 配送部門ログイン時のバグ修正　by 土井
'*				: Rev 12.6.28  返品伝票は発注数量、出荷数量、店舗仕入金額がマイナスになるように修正 by 吉村
'*              : Rev 22.1.6 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>入荷予定照会</title>
</head>

<%
	SESSION("PROCID") = "GSF010"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="160px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,410px,100px">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="" marginheight=5px marginwidth=5px>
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
