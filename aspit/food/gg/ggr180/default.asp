<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: 初期画面を表示
'*  備考		:
'*  更新履歴	: 2002/02/21 Ver 001 版数を001とする  by 宮城
'*				: 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				: 2002/07/02 Rev 1.1.1 在庫締年月''を考慮  by 中本
'*				: 2010/04/26 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*              : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 13.5.7 メニュー売上数計算のバグ修正 by 鈴木
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材ロス分析表</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGR180"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="140px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,500px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
