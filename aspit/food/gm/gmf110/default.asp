<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.1.16 -->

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
'*  更新履歴　　　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2001/09/19 Ver 2.0.0 請求対応  by 山口
'*  更新履歴　　　: 2003/06/10 Ver 3.6.10 発注区分のデフォルト値変更  by 山村
'*  更新履歴　　　: 2004/02/09 Ver 4.2.09 発注区分の名称変更、フォルダ作成条件追加  by 山村
'*  更新履歴　　　: 2004/09/13 Ver 4.9.13 FTPｴﾗｰ送信区分追加  by 山村
'*  更新履歴　　　: 2006/12/21 Rev 6.12.21 項目『受注ﾒｰﾙ受信設定』追加  by 山村
'*  更新履歴　　　: 2009/01/20 Rev 9.1.20 項目『FDB使用区分』『FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ』追加 by 大庭
'*  　　　　　    : 2009/05/29 Rev 9.5.29 項目『ファイネット使用区分』追加 by 土井
'*                : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'*                : 2010/12/01 Rev 10.12.1 請求マスタメンテ前は請求マスタを更新するように変更 by Yamamura
'*                : 2011/05/18 Rev 11.5.18 ユーザー項目変更申請対応 by 江崎
'*                : 2012/10/11 Rev 12.10.1 掲示板ﾒｰﾙ送信対応 by 井上
'*                : Rev 15.4.14 "仕入先名称"と"仕入先略称"における禁則文字種の追加 by 藤本
'*                : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*                : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*                : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                : Rev 23.5.31　V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 森口
'*                : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*                : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>仕入先マスタ</title>
</head>
<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF110"	'Insert 2001/03/16(Fri) By Yamaguchi.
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
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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

