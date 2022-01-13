<%@ Language=VBScript %><% Option Explicit %>
<!-- Rev 22.1.4 -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: default.asp
'*	機能概要	: 初期画面表示
'*	備考		:
'*	更新履歴	: 2001/05/07 Ver 001 版数を001とする  by 中本
'*				: 2001/11/07 Ver 002 項目追加  by 山村
'*				: 2001/12/13 Ver 003 相場品名称変更  by 宮城
'*				: 2001/12/20 Ver 004 アップロード使用可  by 宮城
'*				: 2002/04/22 Ver 005 表示件数追加  by 宮城
'*				: 2002/07/19 Ver 006 企業食材登録追加・リンク先変更(承認)・
'*				:                     食材検索条件追加＆変更  by みやぎ
'*				: 2003/12/22 Ver 007 取扱終了日が過ぎている食材は未使用食材扱い by 山村
'*				: 2005/01/21 Ver 008 ﾚｽﾎﾟﾝｽ改善(第一弾) by 山村
'*				: 2005/01/27 Ver 009 ﾚｽﾎﾟﾝｽ改善(第二弾) by 山村
'*				: 2005/03/11 Rev 5.3.11 配送区分等の追加　by Motono 
'*				: 2005/07/29 Rev 5.7.29 アップロード改変(配送部門・配送パターン・店舗単価適用区分)対応　by toho大森
'*				: 2010/08/02 Rev 10.8.2 商品情報登録からの遷移を追加　by 神田
'*				: 2010/11/25 Rev 10.11.25 全店未使用食材表示の追加 by 東嶋
'*				: 2012/02/27 Rev12.2.27 特定企業（6342502:亀の井）のみダウンロードファイルのヘッダなし、食材CDの[]とじを行わない by 田中
'*				: 2013/02/08 Rev 13.2.8  項目『自社管理項目』追加 by 渡邉
'*				: Rev 13.3.21  メモリ不足エラー対応 by吉村
'*				: Rev 13.5.27  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'*				: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>企業食材一覧</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF480"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	' 画面の使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="190px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,530px,105px"  frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraSearch" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--一覧部分のファイル指定(下)-->
		<frame name="fraList" noresize scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="0px">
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
