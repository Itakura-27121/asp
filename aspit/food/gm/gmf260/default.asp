<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレームを表示
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷s
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2001/11/16 Ver 002 仕入先起動＆複写登録＆検索条件追加  by 宮城
'*              : 2001/12/11 Ver 002 店舗起動時複写登録不可＆エラー修正  by 宮城
'*              : 2001/12/18 Ver 003 エラーメッセージの追加  by 宮城
'*              : 2001/12/26 Ver 004 業者側起動時の業態発注分類のチェック無効  by 宮城
'*              : 2002/03/11 Ver 005 ストアドに起動元判断フラグを引き渡す  by 宮城
'*              : 2002/07/19 Ver 006 複写登録時の発注分類コンボの不具合修正  by 宮城
'*              : 2003/03/03 Ver 007 M_発注分類・M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'*              : 2003/09/16 Ver 007 SELECTにORDER BYを付加  by 山村
'*              : 2003/11/19 エラーメッセージ修正  by 山村
'*              : 2003/12/15 食材コード・食材名検索機能追加  by toho大森
'*              : 2003/12/24 Ver 005 終売日表示対応  by toho大森
'*              : 2004/02/13 Ver 4.2.13 使用食材絞込み対応  by 山村
'*              : 2004/03/30 Ver 4.3.30 発注分類がない場合のバグ修正  by 山村
'*              : 2004/08/09 Ver 4.8.9 複数業態・店舗への複写対応  by toho大森
'*              : 2004/11/18 Ver 4.11.18 最終更新日の追加  by Motono
'*              : 2005/05/18 Ver 5.5.17 配送部門対応 by 山村
'*              : 2006/10/26 Ver 6.10.26 検索条件に取扱終了食材表示追加 by T.Yoshimura
'*              : 2006/11/18 Ver 6.11.18 ｽﾄｱﾄﾞ廃止 by 山村2009/07/22
'*              : 2009/07/22 Rev 9.7.22 仕入先：店舗発注分類がないとエラーとなるバグ修正 by M.Iiduka
'*              : 2009/11/20 Rev 9.11.20 閉店非表示対応  by 池松
'*              : 2009/11/20 Rev 9.12.28 閉店非表示対応バグ修正  by 山村
'*              : Rev 11.6.28 インラインフレーム化 by oisi
'*              :             警告メッセージ、カレンダー等 by 神田
'*              : Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'*              : Rev 13.5.7 未承認食材のオーダーブック登録対応(仕入先起動時)  by sato
'*              : Rev 13.6.15 バグ修正(本部時onloadで仕入先ﾘﾛｰﾄﾞ削除) by tamura
'*              : Rev 13.7.17 バグ修正(店舗検索ポップから戻ってきた時の動作修正) by 原田
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>オーダブックマスタ</title>
</head>

<%

	SESSION("PROCID") = "GMF260"	'Insert 2001/03/16(Fri) By Yamaguchi.
	
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	
%>

<%	
'add 13.5.07 sato
Dim rowSize
	
	if Session("wk_ComType") = 2 then
		'仕入先起動時
		rowSize = "275px"
	else
		'企業起動時
		rowSize = "255px"
	end if
	
'add 13.5.07 sato
	
%>
<frameset rows="<% = rowSize %>,*" frameborder="yes" border="1" framespacing="1" cols="*">
	<frameset cols="*,480px,120px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>
	
<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>
