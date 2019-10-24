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
'*  ファイル名  : default_title.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2005/08/17 Ver 001 版数を001とする  by 山村
'*              : 2007/06/26 Revision 7.6.26          by 田村  発注入力摘要文言追加対応
'*              : Rev 13.9.5 摘要非表示の場合にチェックボックスの配列IDがずれるバグ修正
'************************************************************************
%>
<html>
<!-- Revision 13.9.5 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注入力項目制御マスタ</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GMFC20"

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
	<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,100px" frameborder="YES" border="1" framespacing="1" rows="*"> 
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset cols="50%,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="meisai.asp" marginheight="5px" marginwidth="5px">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraUpdate" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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

