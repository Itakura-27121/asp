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
'*  版数            : 001
'*  機能概要        : 初期画面を表示
'*  備考            :
'*          		: 2010/04/02 Rev 10.4.2 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'************************************************************************
%>

<!-- Revision 10.4.2 -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材別仕入表(仕入先単位)</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
	SESSION("PROCID") = "GSR191"
	
	'メイン
	call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<frameset rows="273px,*" frameborder="yes" border="1" framespacing="1" cols="*"> 
	<frameset cols="*,725px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../gsr190/title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="../gsr190/list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../gsr190/command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
