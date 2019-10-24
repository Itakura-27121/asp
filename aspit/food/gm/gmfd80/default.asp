<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'*  更新履歴　		: 2013/09/24 Rev13.9.24 セッションチェック追加 by 山村
'************************************************************************
%>

<html>
<!-- Revision 13.9.24 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニューアップロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFD80"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="140px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,340px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上中)-->
			<frame name="fraSerch" scrolling="no" src="serch.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="auto" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--一覧部分のファイル指定(下)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="0px">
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
