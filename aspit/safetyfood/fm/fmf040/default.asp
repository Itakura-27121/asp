<%@ Language=VBScript %>
<% Option Explicit %>
<%

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>

<html>
<!--Revision 8.11.20 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>FDBﾕｰｻﾞﾏｽﾀ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%

	SESSION("PROCID") = "fmf040"
	
	SESSION("BrcCD") = 0
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	'Call csCheckUseFunction("fmf040")
	%>
	<frameset cols="350px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,30px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="60px,*" frameborder="no" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
