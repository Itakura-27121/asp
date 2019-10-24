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
'*  ﾌｧｲﾙ名		    : default.asp
'*  版数			: 001
'*  機能概要		: フレーム
'*  備考			:
'*  更新履歴　　	: 2005/03/11 Rev 5.3.11 001 版数を001とする  by 元野
'*  更新履歴　　	: 2005/05/11 Rev 5.5.11 絞り込み機能追加、ﾍﾟｰｼﾞｼﾞｬﾝﾌﾟ機能追加  by 山村
'*  更新履歴　　	: 2005/12/13 Rev 5.12.13 ピッキング日追加  by toho大森
'*  更新履歴　　	: 2006/10/25 Rev 6.10.25 ピッキング日取得部バグ修正  by 山村
'*  更新履歴        : 2007/11/21 Rev 7.11.21 締時間検索時に企業を絞込み条件としていなかった不具合に対応 by 安倍
'*					: 2013/07/22 Rev13.7.22 締時間の表示をIE9.0以上に対応 by 原田
'************************************************************************
%>

<html>
<!-- Revision 7.11.21 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>配送マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMFB70"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Call csCheckUseFunction("GMFB70")
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="195px,*,90px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,480px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
