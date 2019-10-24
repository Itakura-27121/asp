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
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/13 Rev 4.9.13 版数を001とする  by 山村
'*  　　　　　　　: 2005/09/02 Rev 5.9.2 レスポンスアップ対応  by toho大森
'*  　　　　　　　: 2005/09/10 Rev 5.9.10 レスポンスアップ対応(更新部)  by toho大森
'*  　　　　　　　: 2005/11/07 Rev 5.11.7 バグ対応  by toho大森
'*  　　　　　　　: 2005/11/11 Rev 5.11.11 レスポンスアップ対応  by yamamura
'*  　　　　　　　: 2007/04/02 Rev 7.4.2 旧仕入先がNULLの場合のバグ修正  by yamamura
'*  　　　　　　　: 2008/09/01 Rev 8.9.1 棚卸データが同食材で複数件ある場合(部門違い)、
'*  　　　　　　　:                      更新時キー重複エラーになるバグ修正 by M.Iiduka
'************************************************************************
%>
<html>
<!-- Revision 8.9.1 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>棚卸入力(F)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGF280"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="170px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,510px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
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
