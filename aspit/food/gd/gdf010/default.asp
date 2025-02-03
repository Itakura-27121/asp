<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 24.02.02 -->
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
'*  更新履歴　　　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　　　: 2005/10/24 Rev 5.10.24 改善要望対応  by toho大森
'*  更新履歴　　　: 2005/11/29 Rev 5.11.29 加入金が0になるバグ修正  by 山村
'*  更新履歴　　　: 2006/01/20 Rev 6.1.20 by 安倍
'*  更新履歴　　　: 2007/04/26 Rev 7.4.26 引落先銀行設定機能追加 by 安倍
'*  更新履歴　　　: 2007/05/23 Rev 7.5.23 個別設定の入金予定日の注記を削除 by 山村
'*  更新履歴　　　: 2008/12/12 Rev 8.12.12 個別設定の入金予定日を28日まで設定できるよう変更 by 山村
'*  更新履歴　　　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*  更新履歴　　　: 2009/12/3 Rev 9.12.3 項目【現、新　商品固定金額】追加 by Seike
'*　更新履歴　　　: 2010/11/02 Rev 10.11.2 ﾕｰｻﾞｰ項目変更申請対応　by 神田
'*　更新履歴　　　: 2011/05/19 Rev 11.5.19 WEB請求項目追加、ASPITお知らせ自動登録処理追加　by T.Yamamura
'*　更新履歴　　　: 2011/09/13 Rev 11.9.13 企業時、営業担当者項目の追加　by 酒匂
'*　更新履歴      : Rev 12.6.18 システム項目名追加 by 田坂
'*                : Rev 15.2.28 ﾒｰｶｰの場合、請求集計仕入先 に同じｺｰﾄﾞを選択出来る様修正 by tamura
'*              　: Rev 15.7.22 請求業務改善対応 by 藤本
'*                : Rev 15.8.26 請求個別データの新規登録時の不具合対応 by 高木
'*                : Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'*                : Rev 25.02.02 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 廣瀬
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>請求情報マスタメンテ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%

	SESSION("PROCID") = "GDF010"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction("GDF010")
	%>
	<frameset cols="290px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,30px" frameborder="YES" border="1" framespacing="1" cols="*">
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
