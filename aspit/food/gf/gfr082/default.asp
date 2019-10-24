<%@ Language=VBScript %><% Option Explicit %>
<!-- Revision 17.6.20 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	　　: default.asp
'*  版数			: 001
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴		: 2010/04/22 Ver 001 版数を001とする  by Tanaka
'*  　　　　　　　　: 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'*  　　　　　　　　: Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>損益計算書（店舗別）</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GFR082"
	'メイン
	call asMain
	
Sub asMain()		

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction("GFR082")
	%>
	</head>
	
	<frameset rows="125px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,350px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="../gfr080/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gfr080/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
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