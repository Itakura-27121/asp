<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴　　　　: 2001/12/19 Ver 001 版数を001とする  by 田代
'*  　　　　		: 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  更新履歴　　　　: 2009/07/22 Rev 9.7.22 店舗検索機能追加　閉店店舗非表示対応 FCｼﾞｰ・ｻﾞｰ対応 by 大庭
'*					: 2010/04/16 Rev 10.4.16 SVR対応 by oisi
'*  　　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<title>経費実績表</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "gfr050"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="145px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,500px,130px">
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
