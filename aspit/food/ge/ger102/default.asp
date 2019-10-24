<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数　　	: 001
'*  機能概要	: 初期画面を表示
'*  備考		: FCザー機能
'*  更新履歴	: 2009/07/21 Rev 9.7.21 新規作成 By 鈴木
'*  更新履歴	: 2010/04/22 Rev 10.4.22 SVF対応 by tamura 
'************************************************************************
%>

<HTML>
<!-- Revision 10.4.22 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<META name="GENERATOR" content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</SCRIPT>

<TITLE>シフト予定実績表</TITLE>

</HEAD>
<%
	SESSION("PROCID") = "GER102"
	
	'セッションの値設定
	Call cfSessionSet
	'メイン
	Call asMain
	
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

%>	
<FRAMESET cols="*" rows="180px,*" frameborder="YES" border="1" framespacing="1" >
	<FRAMESET cols="*,600px,110px" rows="*" frameborder="YES" border="1" framespacing="1" >
		<FRAME name="title" src="../ger100/title.asp" target="main" scrolling="no"  marginheight="5px" marginwidth="5px">
		<FRAME name="list" src="list.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="5px">
		<FRAME name="fraCommand" src="command.asp" target="main" scrolling="no" marginheight="15px" marginwidth="5px">
	</FRAMESET>
	<FRAME name="main" src="../null.asp" scrolling="no">
</FRAMESET>

<!--フレームが使用できないブラウザでの処理-->
<NOFRAMES>
<BODY bgColor=Silver>
<P>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</P>
</BODY>
</NOFRAMES>
	
</HTML>
<%
End Sub
%>