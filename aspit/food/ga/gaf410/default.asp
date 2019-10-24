<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2003/06/17 Ver 001 版数を001とする  by 藤田
'*  更新履歴　　　  : 2008/06/09 Rev 8.6.9　消費税取込機能追加 by 大庭
'************************************************************************
%>

<html>
<!-- Revision 8.6.9 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上アップロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GAF410"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'業者食材一覧
	%>
		<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--一覧部分のファイル指定(中)-->
				<!--一覧部分のファイル指定(下)-->
				<frame name="fraList" noresize scrolling="no" src="list.asp" marginheight="0px" marginwidth="0px">
			</frameset>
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
