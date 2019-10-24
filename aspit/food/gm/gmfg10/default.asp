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
'*  ファイル名      : default.asp
'*  版数            : 002
'*  機能概要        : フレームを表示
'*  備考            :
'*  更新履歴        : GMFG10を元に作成
'*  更新履歴　　　　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>

<html>
<!-- Revision 9.2.9 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>仕分グループ設定マスタ</title>
</head>

<%

	SESSION("PROCID") = "GMFG10"	'Insert 2001/03/16(Fri) By Yamaguchi.
	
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
<frameset rows="200px,*" frameborder="yes" border="1" framespacing="1" cols="*">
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
