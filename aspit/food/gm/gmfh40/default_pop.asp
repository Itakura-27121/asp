<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : dafault_pop.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 複写初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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

<title>ロケーション設定マスタ(複写登録)</title>
</head>

<%
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	%>
	
<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<!--検索部分のファイル指定(上)-->
	<frame name="fraPopKensaku" scrolling="no" src="kensaku_pop.asp" marginheight="5px" marginwidth="5px">
	<!--明細部分のファイル指定(下)-->
	<frame name="fraPopMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
<%
End Sub
%>
