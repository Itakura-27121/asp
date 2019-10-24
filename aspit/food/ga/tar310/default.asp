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
'*  更新履歴　　	: 2002/08/08 Ver 001 版数を001とする  by 中本
'*  更新履歴		: 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*  更新履歴		: 2003/08/29 Rev 3.8.29 担当者名表示対応  by toho大森
'*  更新履歴		: 2004/11/04 Rev 4.11.4 POS対応による修正  by 山村
'*  更新履歴		: 2004/11/25 Rev 4.11.25 ActiveReport2対応  by 山村
'*  更新履歴		: 2005/04/20 Rev 5.4.20 売伝データ未存在時不具合対応  by toho大森
'*  更新履歴		: 2005/08/22 Rev 5.8.22 売伝データ未存在時(物販)不具合対応  by 山村
'*  更新履歴		: 2010/03/10 Rev 10.3.10 企業・店舗取得共通化(閉店店舗含む)・SVF対応・SVR対応 by tamura
'*  更新履歴		: 2010/05/31 Rev 10.5.31 本日純売上、本日割引券追加 by 田坂
'*  更新履歴		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************
%>

<html>
<!-- Revision 11.8.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>販売日報</title>
</head>
<%
	SESSION("PROCID") = "TAR310"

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
