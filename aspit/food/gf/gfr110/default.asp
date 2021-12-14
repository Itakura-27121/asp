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
'*  更新履歴    : 2007/12/01 Ver 001 版数を001とする  by yumiyama
'*              : 2008/07/03 Rev8.7.3 FC店舗がある場合に検索画面が正しく表示されない不具合に対応
'*              : 2009/07/16 Rev9.7.16 日別出力に対応 by Seike
'*              : 2010/04/01 Rev 10.4.1 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*              : 2010/11/04 Rev 10.11.4 経費に振替実績が加味されているバグを修正 by yamamura
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
	
<%
	SESSION("PROCID") = "gfr110"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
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
	<title>店舗別簡易損益表</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
</head>

<frameset rows="220px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,600px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="title.asp" scrolling="no" marginheight="6px" marginwidth="5px">
		<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="6px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp" scrolling="no" marginheight="6px" marginwidth="5px">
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
