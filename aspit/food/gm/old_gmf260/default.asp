<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/01 Ver 001 版数を001とする  by 大谷s
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*  更新履歴　	 : 2001/11/16 Ver 002 仕入先起動＆複写登録＆検索条件追加  by 宮城
'*  更新履歴　	 : 2001/12/11 Ver 002 店舗起動時複写登録不可＆エラー修正  by 宮城
'*  更新履歴　	 : 2001/12/18 Ver 003 エラーメッセージの追加  by 宮城
'*  更新履歴　	 : 2001/12/26 Ver 004 業者側起動時の業態発注分類のチェック無効  by 宮城
'*  更新履歴　	 : 2002/03/11 Ver 005 ストアドに起動元判断フラグを引き渡す  by 宮城
'*  更新履歴　	 : 2002/07/19 Ver 006 複写登録時の発注分類コンボの不具合修正  by 宮城
'*  更新履歴　	 : 2003/03/03 Ver 007 M_発注分類・M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'*  更新履歴　	 : 2003/09/16 Ver 007 SELECTにORDER BYを付加  by 山村
'*  更新履歴　	 : 2003/11/19 エラーメッセージ修正  by 山村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 3.11.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>オーダブックマスタ</title>
</head>

<%
	SESSION("PROCID") = "GMF260"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="190px,*,60px" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,480px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<frame name="fraCopy" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
