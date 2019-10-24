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
'*  ファイル名　  : pop.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 単価時間設定(特殊)ｳｨﾝﾄﾞｳの初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/02/23 Ver 5.0.0 項目追加・変更 by nishimura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>単価時間設定(特殊)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="250px,*" frameborder="YES" border="1" framespacing="1" >
		<!--タイトル部分のファイル指定(左)-->
		<frameset Rows="*,50px" frameborder="YES" border="1" framespacing="1" >
			<frame name="fraPopList" scrolling="no" src="poplist.asp" marginheight="5px" marginwidth="5px">
			<frame name="fraPopComm" src="popcommand.asp?gmCphase=5" target="main" scrolling="no" marginheight="5" marginwidth="5px">
		</frameset>
		<!--コマンド部分のファイル指定(右)-->
		<frame name="fraPopMeisai" src="../null.asp" marginheight="5px" marginwidth="5px">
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
