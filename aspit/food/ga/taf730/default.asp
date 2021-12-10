<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.12.10 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'*              : 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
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
<title>売上分類別入力</title>
</head>

<%
	
	SESSION("PROCID") = "TAF730"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="140px,2px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,440px,110px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="30px" marginwidth="5px">
		</frameset>
		<frame name="fraNUll" src="../null.asp" scrolling="no" marginheight="0px" marginwidth="0px">
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frameset rows="98px,*" frameborder="no" border="0" framespacing="0" cols="*">
			<frame name="fraMidashi" src="../null.asp" scrolling="auto" marginwidth="5px">
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="5px">	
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
