<%@ Language=VBScript %><% Option Explicit %>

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
'*  備考　　　　　:
'*  更新履歴      : 2010/04/13 Rev 10.4.13 FCザー機能追加 by 田坂
'*                : 2010/08/24 Rev 10.8.24 金額表示区分追加 by 樋野
'*                : 2011/05/16 Rev 11.5.16 金額赤字表示機能を追加
'*                :                        月給人件費/交通費/ｶｳﾝﾄ金額を追加(ｳｲﾝｽﾞｼﾞｬﾊﾟﾝのみ対応) by 神田
'*				  : Rev 12.12.19 ウインズ独自の処理を削除（交通費、ｶｳﾝﾄ金額表示） by 高木
'************************************************************************
%>
<%
	SESSION("PROCID") = "gfr022"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()

Dim xFrameHeight
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	' 画面表示制御対象チェック
	Call csCheckUseFunction(SESSION("PROCID"))

	xFrameHeight = "300px"
	%>
	<html>
	<!-- Revision 12.12.19 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>日次損益表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
	
	<frameset rows="<%=xFrameHeight%>,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,435px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="../gfr020/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="../gfr020/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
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
