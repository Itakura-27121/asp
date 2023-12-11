<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.12.4 -->
<%
'************************************************************************
' Revision : 1.0.0 2001/11/06 by Shido 
'************************************************************************

'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/01 Ver 001 版数を001とする  by 白石
'*  更新履歴　　　: 2004/02/10 Ver 4.2.10 ﾈｯﾄﾜｰｸ接続ﾛｸﾞをはくように変更  by 山村
'*                : Rev 16.10.18 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No6 by 吉村
'*                : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'*                : Rev.23.12.4  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 松本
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
<title>受注データ受信</title>
</head>

<%
	SESSION("PROCID") = "GJS090"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="120px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,130px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="jyusin1.asp" marginheight="5px" marginwidth="5px">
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
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
