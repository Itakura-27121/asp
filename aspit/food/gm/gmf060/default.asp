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
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'*				 : 2003/03/19 Ver 002 店舗CD4桁修正 by 不老
'*				 : 2003/09/30 Rev 3.9.30 自動発注区分の区分２を追加 by 山村
'*				 : 2003/10/31 rev 3.11.27 開店・閉店対応,ローカルＰＧ追加 by 山村
'*				 : 2007/03/30 rev 7.3.30 「FC区分」選択時の「店舗単価適用区分」の設定追加 by 飯塚
'*               : 2011/05/18 rev 11.5.18 ASPIT請求2対応   by 木下
'*               : 2011/06/02 Rev 11.6.2 緊急連絡先の桁チェックを20→100に修正  by 山村
'*               : 2013/07/03 Rev 13.7.3 M_店舗詳細の登録部修正 by tamura
'*               : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'*               : Rev 14.04.01 M_店舗仕入先選択の取引終了日を更新   by 佐藤
'*               : Rev 15.04.14 "店舗名称"における禁則文字種の追加 by 藤本
'*               : Rev 16.04.04 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*               : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*         　　　: Rev 17.9.5  No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'*               : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*               : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*               : Rev 23.12.18 V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'*                : Rev 24.11.08 V2A9-847 V2A9-870 勤怠締プログラム強化 by メーダーヴィ
'************************************************************************
%>

<html>
<!-- Revision 23.12.18 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗マスタ</title>
</head>
<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF060"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	%>
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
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
