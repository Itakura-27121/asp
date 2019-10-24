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
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
%>
<html>
<!--Revision 8.6.16 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上分類マスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	SESSION("PROCID") = "GMFF40"
	'メイン
	call asMain
	
Sub asMain()

	call cfSessionSet
	if not cfSessionChk then exit sub
	Call csCheckUseFunction("GMFF40")
%>
	<frameset  cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
