<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision : 21.10.29 -->

<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/12/20 Ver 001 版数を001とする  by 志藤
'*              : 2002/05/10 Ver 002 検索部の画面調節  by 宮城
'*              : 2002/09/03 Rev 1.1.1 顧客情報（会社名）の表示追加  by 宮城
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>実績入力</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
dim agstrTenpoCd
dim agstrYoyakuDate
dim agstrYoyakuNum

	SESSION("PROCID") = "GIF100"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

	agstrTenpoCd = Request("selTenpoList")
	agstrYoyakuDate = Request("hidYoyakuDate")
	agstrYoyakuNum = Request("txtYoyakuNum")
	
	%>
	<frameset rows="102px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,342px,103px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="auto" marginheight="7px" marginwidth="5px"
			src="list.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>&gif090=<%=Request("gif090")%>">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?gif090=<%=Request("gif090")%>" marginheight="15px" marginwidth="5px">
		</frameset>
		<frameset cols="*,265px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" noresize scrolling="auto" src="meisai.asp?hidPhase=999" marginheight="0px" marginwidth="0px">
			<!--詳細部分のファイル指定(下右)-->
			<frame name="fraSyosai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
