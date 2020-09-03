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
'*  更新履歴　　　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'*                : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************

	SESSION("PROCID") = "GMFH60"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
<!-- Revision 20.8.12 -->	
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>物流センター関連付けマスタ</title>
<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
</SCRIPT>
</head>
<frameset cols="330px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<frameset rows="*,70px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--検索部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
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