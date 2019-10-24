<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/19 Ver 001 版数を001とする  by にしむら
'*  　　　　		 : 2002/07/02 Rev 1.0.1 在庫締年月''を考慮  by 中本
'*              　: 2008/08/28 Rev 8.8.28 実績データを締時の確定値で塗り替え処理追加(VB処理) by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<!-- Revision 8.8.28 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>在庫締処理</title>
</head>

<%
	SESSION("PROCID") = "GGP230"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))	
	
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="125px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,100px">
			<!--タイトル部分のファイル指定(左上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(右上)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(下)-->
			<frame name="fraMeisai" scrolling="auto" src="meisai.asp" marginheight=5px marginwidth=5px>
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
