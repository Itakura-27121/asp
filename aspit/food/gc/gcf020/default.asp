<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' Revision : 22.1.5 
'************************************************************************

'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/18 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2001/12/18 Rev 1.1.0 by J.Y 「SendActiveXHTML」の第２引数を削除
'*  　　　　	  : 2002/04/24 Rev 1.2.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  　　　　      : Rev 22.1.5 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision : 22.1.5 -->
<%
	SESSION("PROCID") = "GCF020"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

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

	<title>請求一覧</title>
	</head>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="120px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,335px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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