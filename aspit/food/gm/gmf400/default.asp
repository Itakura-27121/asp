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
'*  版数　　　　: 003
'*  機能概要　　: 初期画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2000/02/23 Ver 001 版数を001とする  by 中本
'*				: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				: 2001/11/16 Ver 003 締時間変更による修正　by 山村
'*				: 2001/02/20 Ver 1.3.2 相場品区分チェックのバグ修正　by 山村
'*				: 2002/09/09 Ver 1.5.2 自社仕入先CD追加　by 宮城
'*				: 2003/12/05 Ver 3.12.5 発注締時間を初期値は発注切替日に変更　by 山村
'*				: 2004/01/29 Ver 4.1.29 発注区分の名称変更　by 山村
'*				: 2005/10/21 Ver 5.10.21 支払通知書明細区分の初期表示修正　by 山村
'*				: 2010/07/15 Ver 10.7.15 買掛締承認区分追加　by 樋野
'*				: 2010/12/14 Rev 10.12.14 自動食材承認区分を追加　by 神田
'*　　　　　　　: 2010/12/28 Rev 10.12.28 消費税計算区分に部門請求単位を追加　by 神田
'*　            : 2011/04/19 Rev 11.4.8 ﾏｽﾀ単価自動反映区分を追加 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'*				: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加 by 橋本
'*				: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*				: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*				: 2014/01/07 Rev 14.1.7  新受発注対応 by 江﨑
'*				: 2014/05/27 Rev 14.5.27  伝票単価制御区分の文言変更、マスタ単価自動反映区分の初期値変更、
'*				:                         発注締時間・店舗単価強制自動反映区分の非表示対応 by 佐藤
'*				: 2014/06/13 Rev 14.6.13 食材自動切換区分追加 by 江﨑
'*              : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
%>

<html>
<!-- Rev 16.4.4-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>企業仕入先マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMF400"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))'対象外の画面は使用不可にするため。
	%>
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,65px" frameborder="YES" border="1" framespacing="1" cols="*">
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
