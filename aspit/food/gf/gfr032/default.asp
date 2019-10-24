<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名		: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			: ｻﾞｰ機能
'*					: 2010/03/24 Ver 001 版数を001とする by oisi
'*                  : 2010/08/25 Rev 10.8.25 金額表示区分追加 by 樋野
'*  　　　　　　　　: 2011/04/25 Rev 11.4.25 金額赤字表示機能・ｶﾚﾝﾀﾞｰを追加 by 神田
'*					: Rev 12.12.21 検索条件項目追加（交通費、ｶｳﾝﾄ金額表示）
'*					:			   金額表示項目の分析金額(売上基本)考慮
'*					:			   仕入伝票の経費科目データを経費欄に表示
'*					:			   プログラムIDチェック追加					by 高木
'************************************************************************
%>

<%
	SESSION("PROCID") = "gfr032"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<html>
	<!-- Revision 12.12.21 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>店舗別日次損益表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
	
	<frameset rows="210px,*" id="fraParent" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,380px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="../gfr030/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gfr030/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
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
