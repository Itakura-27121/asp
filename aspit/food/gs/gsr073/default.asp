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
'*  ファイル名	: default.asp
'*  機能概要	: 分類別仕入実績表：フレームを表示
'*  備考		: SVR機能
'*  更新履歴	: 2010/03/31 Rev 10.3.31 新規作成 by oisi
'*				: Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: 2012/08/27 Rev 12.8.27 集計分類別出力機能追加　by 酒匂
'*				: 2012/12/12 Rev 12.12.12 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
%>
<!-- Rev 12.12.12 -->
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
<title>分類別仕入実績表</title>
</head>
<%
	SESSION("PROCID") = "GSR073"
	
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
<frameset rows="250px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,485px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../gsr070/title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="2px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../gsr070/command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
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
