<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.11 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「小口現金出納帳」・初期アクセスファイル(FCジー)
'*  備考        : 
'*  更新履歴    : 2010/03/26 Ver 001 新規作成 by 鈴木
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>小口現金出納帳</title>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<%
	SESSION("PROCID") = "GFR161"
	
	'セッションの値設定
	Call cfSessionSet
	
	'メイン
	Call asMain
	
Sub asMain()
		
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 画面表示制御対象チェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="168px,*" frameborder="YES" border="1" framespacing="1" cols="*">
<frameset cols="*,455px,120px" frameborder="YES" border="1" framespacing="1" rows="*">
	<frame name="fraTitle" src="../gfr160/title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	<frame name="fraCommand" src="../gfr160/command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
</frameset>
	<frame name="fraMeisai" src="../null.asp" scrolling="no">
</frameset>
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
</body>
</noframes>
</html>
<%End Sub%>
