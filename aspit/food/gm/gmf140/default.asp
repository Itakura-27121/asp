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
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/15 Ver 001 版数を001とする  by 志藤
'*          　　　: 2005/02/18 Ver 001 絞込検索時のバグ修正  by 山村
'*          　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
	'メイン
	call asMain
	
Sub asMain()
	SESSION("PROCID") = "GMF140"	'Insert 2001/03/16(Fri) By Yamaguchi.

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>企業仕入先選択マスタ</title>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	//-->
	</SCRIPT>
	</head>
	<!-- Revision 17.9.5 -->
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,117px,65px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="" marginheight=5px marginwidth=5px>
			<!--絞込条件部分のファイル指定(左中)-->
			<frame name="fraShiborikomi" scrolling="no" src="shiborikomi.asp" marginheight=5px marginwidth=5px>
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
