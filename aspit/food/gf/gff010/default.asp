<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : default.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ???u?a?E?d?\?|
'*  備考　　　　　:
'*  更新履歴　	 : 2001/10/09 Ver 001 版数を001とする  by 宮城
'*        　	 : 2008/08/20 Rev 8.8.20 対象科目1件の場合にJSエラーが発生するバグ修正 by M.Iiduka
'*               : 2011/05/06 Ver 11.5.6 経費入力支援対応 by 池松
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--Revision 11.5.6 -->
<%
	SESSION("PROCID") = "gff010"
	'セッションの値設定
	call cfSessionSet
	'メイン
	call asMain
	
Sub asMain()		
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<html>
	<!-- Revision 1.1.0 2002/04/11 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>経費予算入力</title>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>
	</head>
	
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,450px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
		<frame name="fraTitle" src="title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp?hidCommandPhase=5" scrolling="no" marginheight="15px" marginwidth="15px">
	</frameset>
		<frame name="fraList" src="../null.asp" scrolling="auto">
	</frameset>
	
	<noframes>
	<body>

	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>

	</body>
	</noframes>
	</html>
<%end sub%>