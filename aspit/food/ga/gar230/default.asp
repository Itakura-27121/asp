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
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: フレーム分割
'*  備考		:
'*  更新履歴	: 2001/11/01 Ver 001 版数を001とする  by 宮城
'*				: 2002/04/24 Rev 1.2.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				: 2002/05/01 Rev 1.2.1 年度の取得関数変更  by 宮城
'*				: 2002/09/27 Rev 1.3.1 前年対象日付を同週同曜日から近似日付の同曜日に変更  by 宮城
'*				: 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*				: 2003/06/19 Rev 3.6.19 グラフへの検索条件表示  by toho大森
'*				: 2006/03/23 Rev 6.3.23 WKの絞込条件追加(バグ修正)  by 山村
'*				: 2006/07/06 Rev 6.7.6 レポート設定後にグラフ表示されるバグ修正 by yamamura
'*				: 2008/04/04 Rev 8.4.4 [同日]表示、[総売上]表示機能追加 by 大庭
'*				: 2010/03/03 Rev 10.3.3 SVF化対応、SVR機能追加、グラフの１項表示日数設定機能追加 by 宮本
'*				: Rev 11.9.28 新売上管理リリースに伴うバグ修正 by 鈴木
'************************************************************************
%>

<html>
<!-- Revision 11.9.28 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>予算実績表（店舗別）</title>
</head>

<%
	SESSION("PROCID") = "GAR230"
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
	<frameset rows="210px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
