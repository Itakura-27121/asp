<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2001/12/03 Ver 001 版数を001とする  by にしむら
'*  　　　　	  : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*          　    : 2007/02/09 Ver 7.2.15 新勤怠人件費対応  by 飯塚
'*          　    : 2007/04/11 Ver 7.4.11 予定時間：表示/非表示の切替追加 by 飯塚
'*                : 2010/03/23 Rev 10.3.23 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision 10.3.23 -->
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
	SESSION("PROCID") = "GER070"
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
	<frameset cols="*" rows="200px,*" frameborder="YES" border="1" framespacing="1" >
	<frameset cols="*,420px,110px" rows="*" frameborder="YES" border="1" framespacing="1" >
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