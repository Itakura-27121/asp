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
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/04 Rev1.0.0  版数を001とする  by 中本
'*  　　　		 : 2002/07/30 Rev1.2.0  ①削除ﾎﾞﾀﾝ追加②M_企業仕入先が未存在時も処理を行う by 中本
'*  　　　		 : 2005/05/29 Rev5.5.29  5:00を許可するように変更
'*               : 2005/07/07 Rev5.7.15  仕入先配送パターン追加対応 by 安倍
'*                : 2006/04/21 Rev6.4.21 企業情報検索時の企業CDの判定の不具合対応 by 安倍
'*                : 2007/06/12 Rev7.6.13 通常配送に全て配送設定無しの設定を可能とする by 安倍
'*				　: 2013/07/12 Rev13.7.12 締時間の表示をIE9.0以上に対応 by 原田
'************************************************************************
%>
<html>
<!-- Revision 13.7.12 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<title>配送基本（締時間）マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMF870"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction("GMF870")
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="160px,*,110px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,400px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
