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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 1.1.1
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2002/01/07 Ver 002 店舗ﾒﾆｭｰ部門マスタ使用  by 宮城
'*  　　　　　　　: 2002/01/11 Rev 1.1.1 店舗メニュー部門マスタが存在しない時
'*  　　　　　　　:                      のバグ修正
'*  更新履歴　　　: 2002/10/24 Rev 1.2.1 新・旧追加  by 宮城
'*  更新履歴　　　: 2009/05/29 Ver 9.5.29 入力チェック部バグ修正  by 大庭
'*  更新履歴　　　: 2010/12/24 Ver 10.12.24 検索部修正(ﾒﾆｭｰ名がNULL時)  by 山村
'*  更新履歴　　　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  更新履歴	　: 2013/07/16 Rev 13.7.16 原価・桁数変更対応 by 原田
'*  更新履歴      : Rev 17.7.6 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*                : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*                : Rev 22.7.22  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'*                : Rev 22.9.21  V2A9-402 メニューマスタ画面における削除エラーの改修 by 大隈     
'*                : Rev 22.10.20 V2A9-439メニューマスタ（店舗メニューマスタ）の分類リストレイアウトくずれ/オーダブック作成支援のエラー改修 by大隈   
'************************************************************************
%>
<html>
<!--Rev 22.10.20-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗メニューマスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	SESSION("PROCID") = "GMF575"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))'対象外の画面は使用不可にするため。
	%>
	<frameset  cols="272px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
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
