<%@ Language=VBScript %>
<% Option Explicit %>
<%
'********************************************************
'                       インクルード
'********************************************************
%>
<!--#include file="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/04/08 Ver 001 版数を001とする  by 鈴木
'*				  :	2010/04/01 Ver 002 SVF対応			by 樋野
'************************************************************************
%>

<HTML>
<!-- Revision 10.4.1 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE>ラベル発行一覧</TITLE>
</HEAD>

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</SCRIPT>
<%
	
	Session("PROCID") = "GJR230"	
	
    Call asMain

Sub asMain()
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<FRAMESET rows="203px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<FRAMESET cols="*,500px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<FRAME name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<FRAME name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<FRAME name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</FRAMESET>
	<!--明細部分のファイル指定(下)-->
	<FRAME name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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





