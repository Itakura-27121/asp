<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/07 Ver 001 版数を001とする  by 大原
'*  更新履歴　　　: 2002/05/21 Ver 002 検索部の初期表示変更  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'/// 起動時　src="title.asp" ///
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision : 1.1.0 2002/05/21 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>部屋マスタ</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GMF690"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定&ログインチェック
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	
	<!-- cols="252px,*"(左右方向の分割数/ｺﾗﾑ幅) framespacing="1"(ﾌﾚｰﾑ間隔) rows="*"(上下方向の分割数/高さ)--> 
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
			
			<!--検索部分のファイル指定(左上)-->
			<!-- src=""(必須;表示HTMLﾌｧｲﾙ指定) marginheight=5px(ﾌﾚｰﾑｾﾙとの上下余白) marginwidth=5px(ﾌﾚｰﾑｾﾙとの左右余白)--> 
			<frame name="fraList" scrolling="auto" src="" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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

