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
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2004/12/22 Rev 001 版数を001とする  by 山村
'*              : 2005/03/02 Rev 5.3.2 停止中企業に対する初期表示処理変更  by toho大森
'*              : 2005/11/29 Rev 5.11.29 システム明細対応  by toho大森
'*              :                        実行ボタン制御バグ対応  by toho大森
'*              : 2005/12/09 Rev 5.12.09 請求履歴を締日を元に取得するように変更  by 山村
'*              : 2005/12/09 Rev 5.12.27 親企業集計を設定している企業は表示しないように変更、その他対応  by 山村
'*              : 2006/01/23 Rev 6.1.23 請求確定処理機能を追加 by 安倍
'*              :                       明細一覧に請求書番号を追加
'*              : 2006/06/19 Rev 6.6.22 検索条件追加、調整金額(前月)の消費税分割、
'*              :                       調整金額の事前入力(仮請求)機能、請求書削除機能 by 安倍
'*              : 2007/05/29 Rev 7.5.29 消費税率取得バグ修正 by Yamamura
'*              : 2008/01/11 Rev 8.1.11 新環境バグ対応＊請求書がない場合、削除処理しないよう修正 by 飯塚
'*              : 2009/05/08 Rev 9.5.8 請求先にメーカーを追加 by 鈴木
'*              : 2010/10/14 Rev 10.10.14 WEB発行処理、優先順位追加　by東嶋
'*              : 2011/05/16 Rev 11.5.16 表示条件に「振込」追加、WEB発行確定時のﾒｰﾙ送信処理追加　by 高木
'*              : 2012/05/31 Rev 12.5.31 WEB発行のチェックを初期値を未チェックに変更　by 山村
'*              : 2014/07/15 Rev 14.7.15 表示条件項目変更、WEB発行確定全選択,全選択解除ボタン追加　by 酒匂
'*              : Rev 14.8.28 調整金額の最大入力桁数変更(7桁→8桁) by 田坂
'*              : Rev 15.3.16  2件目以降の出力時かつ請求書番号無しの場合、請求金額に1件前の請求金額が表示される不具合を修正 by 田坂
'*              : Rev 15.4.15 企業単位に個別設定を行っている場合は、ﾒｰﾙｱﾄﾞﾚｽを個別ではなく、元のﾃﾞｰﾀ(D_請求)から取得する様修正 by tamura
'*              : Rev 15.8.19 No.15_024 請求業務改善(二次)対応 調整金額入力画面の請求書名の取得方法変更  by 森川
'*              : Rev 17.1.30 WEB請求お知らせメールの文言変更 by 末永
'*              : Rev 17.2.27 当月請求金額の計算ﾁｪｯｸ処理追加 by 末永
'*              : Rev 17.3.30 請求モジュール名称変更に伴う、WEB請求お知らせメールの文言変更 by 末永
'*              : Rev 19.1.4  【保守対応】WEB請求お知らせメールの文言変更 by tamura
'*              : Rev 19.4.5  【保守対応】請求処理済正常化対応 by tamura
'*              : Rev 19.10.3  No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 20.1.10  No.76【保守】請求処理操作ログ追加 by 西野
'*              : Rev 20.8.4 【保守対応】タイムアウト対応 タイムアウト時間変更(help-5844) by tamura
'*              : Rev 22.6.15　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*              : Rev 22.11.15 V2A9-455【保守】WEB発行確定について (help-8579) by 松尾
'*              : Rev 23.7.12　V2A9-467 アスピットからの請求書におけるレイアウト変更（s-1211） by 横尾
'*              : Rev 23.12.7  V2A9-98  食の安心情報サービス　リニューアル（s-1162） by 松尾
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'*              : Rev 25.1.28 V2A9-1181 WEB発行確定時に送信されるメールの文言変更の件（s-1401） by 鈴木隆士
'*              : Rev 25.3.6   V2A9-1206 請求書WEB確定通知メールについての対応(help-13259) by 川村
'************************************************************************
%>

<html>
<!-- Rev 25.3.6 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>請求処理</title>
</head>

<%
	SESSION("PROCID") = "GDF020"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="175px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,800px,105px">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
