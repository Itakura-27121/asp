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
'*  ファイル名      : default.asp
'*  機能概要        : 初期画面を表示
'*  備考            :
'*  更新履歴        : 2001/01/23 Ver 001 版数を001とする by 田中
'*                  : 2001/03/16 Ver 002 ﾓｼﾞｭｰﾙの簡略化 by 山村
'*                  : 2001/11/15 Ver 003 項目の削除 by 宮城
'*                  : 2002/11/25 Rev 1.1.1  項目の追加 by 山村
'*                  : 2004/01/28 Rev 4.1.28 項目の追加 by 山村
'*                  : 2006/06/26 Ver 6.6.26 仕入データ(FTP)作成区分のラベル変更
'*                                          FTP詳細設定機能追加
'*                                          FTP用ディレクトリ作成機能追加 by T.Yoshimura
'*                  : 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*                  : 2008/06/04 Rev 8.6.4  店舗数が多い企業でFTP詳細設定の画面が表示されないバグ対応 by 大庭
'*                  : 2009/10/01 Rev 9.10.1 FTP詳細設定の初期表示で自企業選択状態に変更 by 鈴木
'*                  : 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス][FDB加入区分]追加 by Seike
'*                  : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'*                  : 2010/12/01 Rev 10.12.1 請求マスタを更新しないように変更 by Yamamura
'*                  : 2011/05/18 Rev 11.5.18 申請項目、終了店舗表示期間の追加 by T.Yamamura
'*                  : 2011/08/25 Rev 11.8.25 申請項目に" "(スペース)がある場合に反映されないバグ対応 by M.Iiduka
'*                  : 2011/11/22 Rev 11.11.22 FTP設定があってFTP設定対象企業の選択がない場合、FTP設定対象企業に"自企業"が選択されるバグ修正
'*                  :                         ※選択されていたため、そのまま更新すると「店舗CD=0」が意図せず登録される by M.Iiduka
'*                  : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*                  : Rev 15.4.14 "企業名称"と"企業略称"における禁則文字種の追加 by 藤本
'*                  : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                  : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'*                  : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                  : Rev 17.12.12 No.17_002 電子帳簿保存(s-559) by 矢俣
'*                  : Rev 18.10.29 No.18_041 食材マスタ関連機能改修 by松尾み
'*                  : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'*                  : Rev 22.6.13 V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                  : Rev 23.2.7 V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                  : Rev 23.2.17 V2A9-104 食材マスタ自動削除プログラム構築(s-859) by 川上
'*                  : Rev 23.4.12 V2A9-488 管理パターン（トーホー新）の追加 by 徳永
'************************************************************************
%>

<html>
<!--Revision 23.4.12-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>企業マスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%

	SESSION("PROCID") = "GMF010"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
'2006/06/21 Ver 6.6.26 by T.Yoshimura----BEGIN
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
'2006/06/21 Ver 6.6.26 by T.Yoshimura----END
	%>
	<frameset cols="270px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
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
