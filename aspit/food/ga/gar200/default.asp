<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/10/22 Ver 001 版数を001とする  by 宮城
'*              : 2002/01/10 Rev 1.2.0 にしむら グラフタイトル変更・日付ﾌｫｰﾏｯﾄ修正
'*              : 2002/04/24 Rev 1.3.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2002/05/01 Rev 1.3.0 年度の取得関数変更  by 宮城
'*              : 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*              : 2008/06/20 Rev 8.6.20 休前日対応  by M.Iiduka
'*              : 2010/02/13 Rev 10.2.13 SVF化、閉店対応、ｼﾞｰ、SVR機能追加 by 弓山
'*              : 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>予算実績表（曜日別）</title>
</head>

<%
	SESSION("PROCID") = "GAR200"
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
	<frameset rows="155px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,420px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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
