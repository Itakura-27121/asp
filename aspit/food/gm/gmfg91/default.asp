<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' Revision : 1.0.0 2010/03/09 by toino 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: FCジー機能
'*  更新履歴　　　: 2010/03/09 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!--Revision 1.0.0 2010/03/04 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>帳票表示設定マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFG91"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="85px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gmfg90/title.asp" marginheight="5px" marginwidth="5px" >
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../gmfg90/command.asp" marginheight="10px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="auto" src="../gmfg90/meisai.asp" marginheight="5px" marginwidth="5px">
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
