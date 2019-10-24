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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001 
'*  機能概要　　　: ﾌﾚｰﾑ分割
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　    : 2007/02/02 Ver 7.2.6 新勤怠人件費対応
'*          　                           使用可能ユーザチェック追加  by 飯塚
'************************************************************************
%>
<html>
<!-- Revision 7.2.6 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>シフト入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GEF140"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="193px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,440px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="2px">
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
