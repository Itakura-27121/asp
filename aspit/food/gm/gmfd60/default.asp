<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 17.3.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: 初期画面を表示
'*  備考		:
'*  更新履歴	: 2006/08/02 Rev 6.8.2 版数を001とする  by t.tanaka
'*				: 2009/04/14 Rev 9.4.14 表示項目追加(計算単位・表示ｶﾛﾘｰ) & ログ出力部修正  by tamura
'*				: 2009/12/08 Rev 9.12.8 カロリー計算の補助機能を付加	by Seike
'*				: 2010/11/17 Rev 10.11.17 企業による商品関連付けに対応 by 鈴木
'*            　: Rev 15.9.18 不具合対応(afGetSqlJoinTableFdbToFoodの関数に引数追加) by tamura
'*            　: Rev 17.3.17 仕入先CD違いの同食材表示時の不具合対応／タイムアウトエラー改善対応 by 土井
'*              : Rev 22.6.23 V2A9-393 カロリーマスタ　カーソルが入らない(help-7969) by 大隈
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>カロリー入力マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMFD60"
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="155px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,635px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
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
End Sub
%>
