<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 15.6.5 -->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数		: 016
'*  機能概要	: フレーム分割
'*  備考		:
'*  更新履歴	: 2001/08/09 Ver 001 版数を001とする  by 林田
'*				: 2001/11/14 Ver 002 レポート項目(平均組数・平均客数)追加  by 宮城
'*				: 2002/01/07 Ver 003 にしむら グラフタイトル変更
'*				: 2002/04/23 Ver 004 人件費追加 みやぎ
'*				: 2002/04/24 Ver 005 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				: 2002/05/01 Ver 006 年度の取得関数変更  by 宮城
'*				: 2002/05/08 Ver 007 帳票設定確認後バグ修正  by yamamura
'*				: 2002/06/13 Ver 008 店舗開店日・閉店日追加対応  by 宮城
'*				: 2003/02/26 Ver 009 店舗開店日・閉店日とりあえずｺﾒﾝﾄ、年度チェックをコメント化  by 不老
'*				: 2003/04/09 Ver 010 グラフに検索条件を表示するように変更  by 山村
'*				: 2003/06/16 Ver 011 初期表示日付を変更  by 山村
'*				: 2003/06/19 Ver 012 1.8.3を有効に  by toho大森
'*				: 2004/07/02 Ver 013 業態別基本マスタ情報対応 GAR450とcrw.asp共有  by yamamura
'*				: 2004/08/05 Ver 014 店舗検索時にエラーになるバグ修正 by yamamura
'*				: 2006/07/06 Ver 015 レポート設定後にグラフ表示されるバグ修正 by yamamura
'*				: 2010/03/11 Ver 016 SVF化、ｼﾞｰｻﾞｰSVR機能追加 by 鈴木
'*	            : 2015/06/05 Rev.017 平均客数算出方法変更 by 田中
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<!-- Revision 15.6.5 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>時間別売上</title>
</head>

<%
	SESSION("PROCID") = "GAR030"
	
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="198px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,428px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
	<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
