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
'*  更新履歴　　　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
	'メイン
	call asMain
	
Sub asMain()

	SESSION("PROCID") = "GMFE30"

	' セッション値を設定
	Call cfSessionSet
	' セッションチェック
	If Not cfSessionChk Then Exit Sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>関連仕入先マスタ</title>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

	<!-- Revision 7.4.25 -->
	<frameset cols="270px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,117px,65px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--絞込条件部分のファイル指定(左中)-->
			<frame name="fraShiborikomi" scrolling="no" src="shiborikomi.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--明細部分のファイル指定(右)-->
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
