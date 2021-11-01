<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.10.29 -->

<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 林田
'*  更新履歴　　　: 2001/11/20 Ver 002 諸口対応  by 山村
'*  更新履歴　　　: 2001/12/13 Ver 003 諸口・相場品関連変更  by 宮城
'*  更新履歴　　　: 2002/04/08 Ver 004 ボタンを上部にも追加  by 宮城
'*  更新履歴　　　: 2002/05/09 Ver 005 ボタン表示時の不具合修正  by 宮城
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材仕入先選択</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	Dim agstrSql		'SQL文字列

	SESSION("PROCID") = "GMF220"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then 
		call asErrorHTML
	end if
	
	'表示件数取得	
	agstrSql = "SELECT 従業員数 FROM M_企業 WHERE 企業CD = " & Session("wk_ComCD")
		
	objRS.Open agstrSql,objConn,3

	if (objRs.eof) then
		call asErrorHTML
	end if
	
	%>
	<frameset  cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,80px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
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
	call cfCloseDatabase
end sub
%>
