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
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2001/10/11 Ver 001 版数を001とする  by 中本
'*  更新履歴　　	: 2002/01/10 Rev 1.2.0 にしむら グラフタイトル変更
'*  更新履歴		: 2002/04/24 Rev 1.3.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  更新履歴		: 2002/05/01 Rev 1.3.0 年度の取得関数変更  by 宮城
'*  更新履歴		: 2002/05/30 Rev 1.3.0 年度の取得部分変更  by 中本
'*  更新履歴		: 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*  更新履歴		: 2003/06/19 Rev 3.6.19 グラフへの検索条件表示  by toho大森
'*  更新履歴		: 2009/07/14 Rev 9.7.14 日付指定対応 店舗検索機能対応　by 大庭
'*	更新履歴		: 2010/02/09 Rev 10.2.9 表示フラグ対応、SVR対応 by 田中
'*	更新履歴		: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
%>
<html>
<!-- Revision 11.2.14 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>予算実績表（週別）</title>
</head>

<%
	SESSION("PROCID") = "GAR190"
	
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
	<frameset rows="205px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
