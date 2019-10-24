<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*  更新履歴		: 2006/03/22 Ver 6.3.22 店舗メニューアップロードが行えないバグ修正 by 山村
'*  更新履歴		: 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
'************************************************************************
%>

<html>
<!-- Revision 11.8.23 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗メニューアップロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "TMFA70"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
		<frameset rows="160px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,460px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上中)-->
				<frame name="fraSerch" scrolling="no" src="serch.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="auto" src="command.asp" marginheight="5px" marginwidth="5px">
			</frameset>
			<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="295px,*">
			<!--更新対象店舗部分のファイル指定(中)-->
				<frame name="fraTenpo" scrolling="no" src="../null.asp" marginheight="0px" marginwidth="0px">
			<!--一覧部分のファイル指定(中)-->
				<!--一覧部分のファイル指定(下)-->
				<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="0px">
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
