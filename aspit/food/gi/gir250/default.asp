<%@ Language=VBScript %>
<% Option Explicit %>

<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'*  　　　　	  : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  　　　　	  : 2002/05/01 Rev 1.1.0 顧客店舗追加対応  by 宮城
'*				  : 2007/11/14 Rev 7.11.14 検索ボタン削除明細に追加  by 弥富
'*  更新履歴　　　: 2010/04/16 Rev 10.4.16 閉店店舗対応、帳票SVF化  by 田中
'*  　　　　　　  : 2010/06/09 Rev 10.6.9 地域が１件時のバグ修正(親子コンボ引き渡し変数間違い)  by 田中
'*                : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>顧客台帳</title>
<!-- Revision 16.4.4  -->
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GIR250"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	 '画面の使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))
	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="80px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,200px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
<!--20071031弥富Del_start-->
			<!--<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="2px">-->
			<!--コマンドボタン部分のファイル指定(上右)-->
<!--20071031弥富Del_start-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--検索部分のファイル指定(上中)-->
			<!--<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="2px">-->
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" scrolling="auto" src="meisai.asp" marginheight="0px" marginwidth="0px">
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
