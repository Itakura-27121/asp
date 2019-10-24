<%@ Language=VBScript %>
<% Option Explicit %>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision : 1.1.0 2002/04/25 -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　　: 2002/04/25 Ver 002 店舗CDを検索条件に追加  by 宮城
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>顧客一覧</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GIF180"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="147px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,550px,103px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" marginheight="0px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?gif080=<%=Request("gif080")%>" marginheight="25px" marginwidth="5px">
		</frameset>
		<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" noresize scrolling="no" src="../null.asp" marginheight="0px" marginwidth="0px">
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
