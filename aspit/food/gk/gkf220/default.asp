<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
%>

<html>
<!-- Revision 10.8.30-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>買掛締承認</title>
</head>

<%
	SESSION("PROCID") = "GKF220"	

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction("GKF220")

	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction("GKF220")
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="120px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,440px,100px">
			<!--タイトル部分のファイル指定-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight=5px marginwidth=5px>
			<!--コマンド部分のファイル指定-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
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
