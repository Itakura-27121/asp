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
'*  ファイル名	: default.asp
'*  版数		: 006
'*  機能概要	: 初期画面を表示
'*  備考		:
'*  更新履歴	: 2002/01/09 Ver 001 版数を001とする  by 中本
'*				: 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				: 2002/07/02 Rev 1.1.1 在庫締年月''を考慮  by 中本
'*				: 2009/10/26 Rev 9.10.26 半製品を出力しないよう修正(暫定処理)  by 山村
'*				: 2010/05/07 Rev 10.5.7 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*				: 2011/01/20 Rev 11.1.20 本部・配送部門と店舗間で同日・同食材で入庫・出庫の両振替データが存在する場合にエラーとなるバグを修正 by 鈴木
'************************************************************************
%>
<html>
<!-- Revision 11.1.20 -->
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材入出庫照会</title>
</head>
<script Language="JavaScript">
	<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	-->
</script>

<%
	SESSION("PROCID") = "GGF140"	
	
	'メイン
	Call asMain
	
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="150px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,500px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
</noframes>
</html>
<%
End Sub
%>
