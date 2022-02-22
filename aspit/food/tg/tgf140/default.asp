<%@ Language=VBScript %>
<% Option Explicit %>

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル
'*  備考        : 
'*  更新履歴    : Rev 13.7.29 アイビー向け開発のためggf140より分割し作成 by 江崎
'*  更新履歴    : Rev 13.11.29 絞込条件追加、実棚卸数表示 by 酒匂
'*  更新履歴    : Rev 14.05.19 洗い替え単価を使用しないように変更 by 山村
'*              : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 22.2.21 -->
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
	SESSION("PROCID") = "TGF140"	
	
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
<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,680px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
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
