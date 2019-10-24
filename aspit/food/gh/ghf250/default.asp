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
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/01 Rev6.8.9 新規作成 by 安倍
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<!-- Revision 6.8.9 -->
<%
	SESSION("PROCID") = "GHF250"
	'メイン
	Call asMain
	
Sub asMain()
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	if Not cfSessionChk Then Exit Sub
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>メニュー出数予測</title>
	<script language="JavaScript">
<!--//
history.forward();	//ブラウザの戻るボタンを無効化
//-->
	</script>
	</head>
	<frameset cols="390px,*" frameborder="yes" framespacing="1" rows="*">
		<frameset rows="*,40px" frameborder="yes" framespacing="1" cols="*">
			<!-- 検索条件指定画面 -->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px">
			<!-- コマンド画面 -->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="10px" marginwidth="10px">
		</frameset>
		<frameset rows="60px,*" frameborder="yes" boborder="yes" framespacing="1" cols="*">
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
