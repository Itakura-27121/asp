<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.1.18 -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/07 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2003/06/10 Ver 3.6.10 発注区分の初期値を仕入先マスタから取得  by 山村
'*  更新履歴　　　: 2004/01/29 Ver 4.2.9 発注区分の名称変更、フォルダ作成条件追加  by 山村
'*				  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*                : Rev 15.4.14 "営業所名称"と"営業所略称"における禁則文字種の追加 by 藤本
'*                : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                : Rev 17.6.6 【保守対応】受注データサーバーパスの初期値不具合修正 by 末永
'*                : Rev 18.7.20 No.18_040  営業所マスタのデータサーバパス初期値変更(s-700) by 末永
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                : Rev 23.12.18 V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'*                : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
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
<title>仕入先営業所マスタ</title>
</head>
<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF120"	'Insert 2001/03/16(Fri) By Yamaguchi.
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
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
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
end sub
%>

