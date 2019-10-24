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
'*  ファイル名	: degfault.asp
'*  版数		: 001
'*  機能概要	: 初期画面を表示
'*  備考		: SVR機能
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<html>
<!--Revision 10.3.24 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>小口現金支出一覧表</title>
</head>
<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<%
	SESSION("PROCID") = "GFR153"
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="120px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,550px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../gfr150/title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上右)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="10px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../gfr150/command.asp" marginheight="5px" marginwidth="0px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
