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
'*  ファイル名      : default.asp
'*  機能概要        : 初期画面を表示
'*  備考            :
'*  更新履歴        : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*                  : 2008/01/11 Ver 8.1.11 新環境バグ対応 by 飯塚
'*                  : 2008/07/23 Ver 8.7.23 ﾛｲﾔﾘﾃｨ計算機能追加 by 大庭
'*                  : 2010/01/08 Ver 10.1.8 明細修正時に更新条件がおかしくなるバグ修正 by 山村
'*                  : 2010/09/06 Ver 10.9.6 未処理分の検索時に買掛締が終わっていない分も処理対象になっていたバグ修正 by 山村
'*                  : 2011/03/07 Ver 11.3.7 FC請求処理改善に合わせて各所修正 by 鈴木
'*                  : 2012/06/04 Ver 12.6.4 値引きで"－"から"+"に変更した際にデータが正しく更新されないバグ修正 by 山村
'*                  : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'*                  : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'*                  : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>

<html>
<!-- Rev 22.1.7 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>請求処理</title>
</head>

<%
	SESSION("PROCID") = "GOF030"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<frameset rows="155px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,440px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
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
end sub
%>
