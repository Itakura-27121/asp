<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2008/05/08 Rev 8.5.8 新規作成  by 山内
'*  更新履歴		: 2008/07/28 Rev 8.7.28 0除算のバグ修正  by 山村
'*  更新履歴		: 2010/03/12 Rev 10.3.12 企業・店舗取得共通化(閉店店舗含む)・SVF対応 by tamura
'*  更新履歴		: 2010/11/01 Rev 10.11.1 時間帯別内訳のバグ修正 by M.Iiduka
'*  更新履歴		: 2011/08/24 Rev 11.8.24 新売上管理対応  by 橋本
'*  更新履歴	  　: 2011/10/04 Rev 11.10.4 新売上の影響によるバグ修正(ﾃｰﾌﾞﾙ項目名の曖昧対応) by 土井
'************************************************************************
%>

<html>
<!-- Revision 11.10.4 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>営業日報</title>
</head>
<%
	SESSION("PROCID") = "TAR700"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="125px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,400px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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
