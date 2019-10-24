<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision : 1.0.0 2001/12/13 -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2006/07/24 Ver 002 版数を002とする  by 山村
'*          　　　: 2012/05/28 Rev 12.5.28 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>予約用メニューマスタ</title>
</head>
<!-- Revision 12.5.28 -->
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GMF720"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
%>
		<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
			<frameset rows="*,115px,65px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--検索部分のファイル指定(左上)-->
				<frame name="fraList" scrolling="auto" src="" marginheight=5px marginwidth=5px>
				<!--絞込条件部分のファイル指定(左中)-->
				<frame name="fraShiborikomi" scrolling="no" src="shiborikomi.asp" marginheight=5px marginwidth=5px>
				<!--コマンドボタン部分のファイル指定(左下)-->
				<frame name="fraCommand" scrolling="no" src="" marginheight=5px marginwidth=5px>
			</frameset>
			<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(右上)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
				<!--明細部分のファイル指定(右)-->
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
