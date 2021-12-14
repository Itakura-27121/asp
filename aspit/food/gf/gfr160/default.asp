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
'*  機能概要    : 
'*  備考        : 
'*  更新履歴    : 2008/03/21 Ver 001 版数を001とする  by 姫原
'*              : 2008/12/04 Ver 8.11.18 購入先の追加/CSVダウンロードの追加/閉店店舗対応 by 北原
'*              : 2010/03/26 Ver 003 帳票SVF化対応、ｼﾞｰ/ｻﾞｰ/SVR機能追加、閉店店舗対応 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>小口現金出納帳</title>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<%
	SESSION("PROCID") = "GFR160"
	
	'セッションの値設定
	Call cfSessionSet
	
	'メイン
	Call asMain
	
Sub asMain()
		
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 画面表示制御対象チェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="143px,*" frameborder="YES" border="1" framespacing="1" cols="*">
<frameset cols="*,455px,120px" frameborder="YES" border="1" framespacing="1" rows="*">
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
