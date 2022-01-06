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
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/10/09 Ver 001 版数を001とする  by 宮城
'*              : 2002/04/24 Rev 1.1.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2006/03/28 Rev 6.3.29 検索条件に経費、人件費の取得先を設定できる機能追加 by 安倍
'*              : 2010/03/24 Rev 10.3.24 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*              : 2010/08/25 Rev 10.8.25 金額表示区分追加 by 樋野
'*              : 2011/04/25 Rev 11.4.25 金額赤字表示機能・ｶﾚﾝﾀﾞｰを追加 by 神田
'*              : Rev 12.12.21 検索条件項目追加（交通費、ｶｳﾝﾄ金額表示）
'*              :              金額表示項目の分析金額(売上基本)考慮
'*              :              仕入伝票の経費科目データを経費欄に表示
'*              :              プログラムIDチェック追加                by 高木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<%
	SESSION("PROCID") = "gfr030"
	'セッションの値設定
	Call cfSessionSet
	'メイン
	Call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<html>
<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>店舗別日次損益表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
</head>
	
<frameset id="fraParent" rows="185px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,380px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	</frameset>
	<frame name="fraMeisai" src="../null.asp" scrolling="no">
</frameset>

<noframes>
	<body>

	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>

	</body>
</noframes>
</html>
<%End Sub%>
