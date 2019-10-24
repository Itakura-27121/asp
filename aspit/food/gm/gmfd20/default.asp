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
'*  更新履歴　　　: 2006/07/12 Rev6.7.19 新規作成 by 安倍
'************************************************************************
	'メイン
	call asMain
	
Sub asMain()
	SESSION("PROCID") = "GMFD20"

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
<title>食材選択マスタ</title>
<SCRIPT Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>
<!-- Revision 6.7.19 -->
	<frameset cols="285px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,215px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!-- 基本食材一覧画面 -->
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
			<!-- 絞込条件指定画面 -->
			<frame name="fraShiborikomi" scrolling="no" src="shiborikomi.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,150px" frameborder="YES" border="1" framespacing="1" rows="*">
				<!-- タイトル画面 -->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
				<!-- コマンド画面 -->
				<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
			</frameset>
			<!-- 明細画面 -->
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
