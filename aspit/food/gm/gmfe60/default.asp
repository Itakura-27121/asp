<%@ Language=VBScript %><% Option Explicit %>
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
'*  更新履歴　　　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
	'メイン
	call asMain
	
Sub asMain()
	SESSION("PROCID") = "GMFE60"

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<!-- Revision 7.9.7 -->
<title>担当業務設定</title>
<script Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

	<frameset cols="350px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,70px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!-- 検索画面 -->
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
			<!-- コマンド画面 -->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!-- タイトル画面 -->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!-- 明細画面 -->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
