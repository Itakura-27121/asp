<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/01 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<!-- Revision 1.0.0 2002/02/01 -->
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材廃棄一覧</title>
</head>

	<SCRIPT Language="JavaScript">
		<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
		-->
	</SCRIPT>


<%
	SESSION("PROCID") = "GGF050"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	
		<frameset cols="*,480px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraSearch" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCmd" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		
		<!--明細部分のファイル指定(下)-->
		<frame name="fraIchiran" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	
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
