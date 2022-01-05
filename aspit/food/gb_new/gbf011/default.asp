<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->

<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴　　　  : 2005/04/08 Ver 001 FC対応用にgbf010を元に新規作成 by 後藤
'*                  : 2006/01/25 Rev 7.1.25 時間給個別UP対応 by 香山
'*　　　　　　      : 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'*　　　　　　      : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>応援入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	'2005/04/08 FC対応 by goto --------s
	SESSION("PROCID") = "GBF011"
	'2005/04/08 FC対応 by goto --------e
		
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
	<% 'FC対応 2005/04/08 by goto ------s %>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="200px,*,65px">
	<% 'FC対応 2005/04/08 by goto ------e %>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,425px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="../gbf010/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
