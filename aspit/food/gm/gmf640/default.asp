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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2001/11/15 Ver 002 締時間を任意に設定できるように変更  by 山村
'************************************************************************
%>


<%
	SESSION("PROCID") = "GMF640"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<html>
	<!-- Revision 1.0.1 2001/12/04 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>

	<title>発注締時間設定</title>
	</head>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="85px,95px,*,65px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,290px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="12px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="7px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(上)-->
		<frame name="fraMeisai_Top" scrolling="auto" src="meisai_top.asp?firstflg=1" marginheight="5px" marginwidth="5px">
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp?firstflg=1" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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