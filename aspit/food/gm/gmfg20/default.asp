<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : 初期画面を表示
'*  備考            :
'*  更新履歴        : GMF10を元に作成
'*  更新履歴　　　　: 2009/04/15 Ver 001 版数を001とする  by 田中
'*  更新履歴        : 2011/05/18 Rev 11.05.18 申請項目・緊急連絡先追加対応、お知らせ自動登録機能追加 by 佐藤
'*                  : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                  : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                  : Rev 23.4.11 V2A9-98 食の安心情報サービスリニューアル by 村山
'*					: 2024/01/5 Rev 24.01.5 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 中間
'*                  : Rev 24.2.7  V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!--Reivision 23.2.7-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メーカーマスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%

	SESSION("PROCID") = "GMFG20"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset cols="262px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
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
