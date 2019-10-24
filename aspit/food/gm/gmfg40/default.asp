<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名    : default.asp
'*  版数          : 001
'*  機能概要      : フレームを表示
'*  備考          :
'*  更新履歴      : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
%>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<!-- Revision 9.5.20 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</SCRIPT>

<TITLE>店舗別食材取扱終了設定</TITLE>
</HEAD>

<%
	SESSION("PROCID") = "GMFG40"
	
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<FRAMESET rows="340px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<FRAMESET cols="*,680px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<FRAME name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<FRAME name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<FRAME name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</FRAMESET>
	<!--明細部分のファイル指定(下)-->
	<FRAME name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</FRAMESET>

<!--フレームが使用できないブラウザでの処理-->
<NOFRAMES>
<BODY>
<P>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</P>
</BODY>
</NOFRAMES>
</HTML>
<%
End Sub
%>
