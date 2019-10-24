<%@ Language=VBScript %>
<% Option Explicit %>
<%
%>
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴		: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 1.0.0 2001/10/05 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売掛入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GCF010"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="120px,*,65px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,425px,130px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
