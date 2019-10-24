<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  更新履歴　　　: 2004/03/17 Ver 4.3.16 初版登録  by 山村
'*  更新履歴　　　: 2004/08/25 Ver 4.8.26 頁切替ボタンをレイヤ化  by 山村
'*  更新履歴　　　: 2005/03/08 Ver 5.3.8 配送部門対応  by 山村
'************************************************************************
%>
<!-- Revision : 5.3.8 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注入力</title>
</head>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
	SESSION("PROCID") = "GHF170"	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
%>
	<frameset rows="98px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,140px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="3px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="3px" marginwidth="5px">
		</frameset>
		<frameset cols="300px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" marginheight="5px" marginwidth="2px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
