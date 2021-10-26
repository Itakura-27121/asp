<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.10.26 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2000/02/22 Ver 001 ?A???d001?A?・?e  by ???{
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2006/09/13 Rev 6.9.13 ActiveReport2対応/前回残高の表示を削除 by 安倍
'*              : 2010/03/23 Rev 10.3.23 SVF対応 by 弓山
'*              : 2010/08/04 Rev 10.8.4 表示区分追加 by 樋野
'*              : Rev 19.7.25  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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
<title>入金確定書</title>
</head>

<%
	SESSION("PROCID") = "GKR100"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="120px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,400px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
