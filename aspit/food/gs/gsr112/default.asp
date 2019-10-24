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
'*  ファイル名  : default.asp
'*  版数        : 001
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2010/04/23 Rev 10.4.23 FCザー機能追加 by 田坂
'************************************************************************
%>
<!-- Revision 10.4.23 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();
	
//-->
</script>
<title>食材別推移表</title>
</head>

<%

	SESSION("PROCID") = "GSR112"	
	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="230px,*" frameborder="yes" border="1" framespacing="0" cols="*"> 
		<frameset cols="*,700px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gsr110/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="../gsr110/list.asp" marginheight="0px" marginwidth="0px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../gsr110/command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
			<!--明細部分のファイル指定(下)-->
			<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
