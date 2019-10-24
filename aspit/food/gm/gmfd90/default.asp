<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : 初期画面を表示
'*  備考            :
'*  更新履歴        : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'*  　　　　        : 2011/07/26 Ver 11.7.26 消費税計算区分表示のバグ修正  by 土井
'*  　　　　        : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'*  　　　　        : Rev 12.8.6 発注コメント機能追加対応 by tamura
'*  　　　　        : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'*  　　　　        : Rev 15.7.14 No.14_037 各種メール受信設定 メール受信設定ボタンの削除 by 福岡
'*  　　　　        : Rev 17.3.28 No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 佐藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 17.3.28 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>取引設定マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFD90"
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	If afNotDebug() Then
		Call csCheckUseFunction(SESSION("PROCID"))
	End If
	%>
<frameset cols="282px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset rows="*,70px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--リスト部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="command.asp"  marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset rows="60px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上中)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--明細部分のファイル指定(右下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>

