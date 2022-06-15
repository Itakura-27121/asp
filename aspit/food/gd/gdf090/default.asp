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
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: フレーム分割
'*  備考		:
'*  更新履歴　　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'*      　      : 2012/05/07 Rev 12.5.7 請求書番号の文字型対応 by 土井
'*              : Rev 22.6.15  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'************************************************************************
%>

<html>
<!-- Revision 22.6.15 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>支払集計処理</title>
</head>

<%
	SESSION("PROCID") = "GDF080"	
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
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="140px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,650px,105px">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
