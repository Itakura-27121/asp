<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2002/02/25 Ver 001 版数を001とする  by 宮城
'*              : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2003/11/25 Rev 3.11.25 人件費の経費実績がない場合にのみ日別実働から出すように修正  by 山村
'*              : 2007/09/03 Rev 7.9.3 検索クエリを最適化 by 安倍
'*              : 2010/04/22 Rev 10.4.22 SVF化、FCE･FCR･SVR対応  by Tanaka
'*              : 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'*              : Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 25.04.16 help-13655 損益計算書（店舗別）が出力されない by 高柳
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>損益計算書（店舗別）</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GFR080"
	'メイン
	call asMain
	
Sub asMain()		

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction("GFR080")
	%>
	</head>
	
	<frameset rows="125px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,350px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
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
<%end sub%>
