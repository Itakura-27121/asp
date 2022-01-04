<%@ Language=VBScript %><% Option Explicit %>
<!--Revision 22.1.4-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/08/20 Ver 001 版数を001とする  by 宮城
'*  更新履歴　	 : 2002/02/01 Ver 001 単価追加対応  by 宮城
'*  　　　　		 : 2002/04/24 Rev 2.3.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  　　　　		 : 2002/04/26 Rev 2.4.1 年月の初期表示変更  by 中本
'*  　　　　		 : 2002/06/19 Rev 2.5.1 食事回数追加  by 中本
'*  　　　　		 : 2002/10/10 Rev 2.6.1 食事削除＆店舗起動時の社員非表示対応(トリドール対応)  by 宮城
'*  　　　　	   　: 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'*  　　　　	   　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>勤怠一覧表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "GBR020"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	%>	
	<frameset rows="147px,*" cols="*">
	<frameset cols="*,465px,118px" cols="*">
		<frame name="title" src="title.asp" target="main" scrolling="no"  marginheight="10px" marginwidth="2px">
		<frame name="list" src="list.asp" target="main" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="10px">
	</frameset>
		<frame name="main" src="../null.asp" scrolling="no">
	</frameset>
	
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
	</noframes>
	
	</html>
<%end sub%>