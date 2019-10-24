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
'*  版数		: 001
'*  機能概要	: フレーム分割
'*  備考		: FCザー機能
'*  更新履歴	: 2009/07/14 Rev 9.7.14 新規作成  by 鈴木
'*				: 2010/02/02 Rev 10.2.2 グラフの１項表示日数設定機能追加 by 鈴木
'************************************************************************
%>

<HTML>
<!-- Revision 9.7.14 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</SCRIPT>
<TITLE>予算実績表（日別）</TITLE>
</HEAD>

<%
	SESSION("PROCID") = "GAR182"
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

%>

<FRAMESET rows="235px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
	<FRAMESET cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<FRAME name="fraTitle"   scrolling="no" marginheight="5px" marginwidth="5px" src="../gar180/title.asp" >
		<!--検索部分のファイル指定(上中)-->
		<FRAME name="fraKensaku" scrolling="no" marginheight="5px" marginwidth="5px" src="kensaku.asp?hidPhase=0">
		<!--コマンド部分のファイル指定(上右)-->
		<FRAME name="fraCommand" scrolling="no" marginheight="5px" marginwidth="5px" src="../gar180/command.asp">
	</FRAMESET>
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
	<FRAME name="fraMeisai" scrolling="no" marginheight="5px" marginwidth="5px" src="../null.asp">
</FRAMESET>

<!--フレームが使用できないブラウザでの処理-->
<NOFRAMES>
<BODY>
<P>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</BODY>
</NOFRAMES>
</HTML>

<%
End Sub
%>
