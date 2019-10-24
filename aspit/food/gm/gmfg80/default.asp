<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/03/10 Ver 001 版数を001とする  by 樋野
'*                : Rev 14.2.26 フレーム右下部のスクロールバーが表示されるように修正 by 田坂
'************************************************************************
	'メイン
	call asMain
	
Sub asMain()
	SESSION("PROCID") = "GMFG80"	

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>SVR関連付けマスタ</title>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	//-->
	</SCRIPT>
	</head>
	<!-- Revision 10.3.10 -->
	<frameset cols="310px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,170px,65px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight=5px marginwidth=5px>
			<!--絞込条件部分のファイル指定(左中)-->
			<frame name="fraShiborikomi" scrolling="no" src="shiborikomi.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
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
