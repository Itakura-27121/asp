<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.10 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2008/03/14 Ver 001 版数を001とする  by 姫原
'*              : 2008/11/13 Ver 002 検索機能追加     by 土井
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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
<title>小口現金締</title>
</head>

<%
	SESSION("PROCID") = "GFF140"	
	'メイン
	call Main
	
Sub Main()
	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="125px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,450px,100px" >
			<!--タイトル部分のファイル指定(左上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px >
			<!--検索部分のファイル指定(中央)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight=5px marginwidth=5px >
			<!--コマンドボタン部分のファイル指定(右上)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px >
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*" >
			<!--明細部分のファイル指定(下)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px >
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
