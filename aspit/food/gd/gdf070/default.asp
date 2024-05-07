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
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/06/20 Ver 001 版数を001とする  by 山村
'*          　    : 2007/03/20 Ver 7.3.20 エラーログ出力追加  by 飯塚
'*          　    : 2009/05/25 Ver 9.5.25 アスピット請求改善  by 北原
'*          　    : 2017/04/06 Ver 17.4.6 DL件数チェック追加 by 樋野
'*          　    : Rev 22.6.13  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'*          　    : Rev 24.5.7   V2A9-993 請求CSVダウンロードの楽楽明細連携用フォーマットの仕様に関して by 村山
'************************************************************************
%>
<html>
<!-- Revision 17.4.6 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ＣＳＶダウンロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GDF070"	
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
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<!--検索部分のファイル指定(左上)-->
		<frameset rows="80px,*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(右上)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
			<!--明細部分のファイル指定(右)-->
				<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="15px" marginwidth="15px">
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
