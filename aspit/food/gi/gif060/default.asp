<%@ Language=VBScript %>
<% Option Explicit %>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision : 1.0.1 2002/05/09 -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'*  　　　　		 : 2002/05/09 Rev 1.0.1 顧客情報（会社名）の表示追加  by 中本
'*  更新履歴　　　: 2002/05/10 Rev 1.0.1 検索部の画面調節  by 宮城
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>予約入力(部屋・時間)</title>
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

	SESSION("PROCID") = "GIF060"	
	'メイン
	call asMain
	
Sub asMain()
	dim xPix

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

	agstrTenpoCd = Request("selTenpoList")
	agstrYoyakuDate = Request("hidYoyakuDate")
	agstrYoyakuNum = Request("txtYoyakuNum")
	
	if Request("gif090") = "1" then
		xPix = "30px"
	else
		xPix = "25px"
	end if
	%>
	<frameset rows="102px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,342px,103px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="auto" marginheight="7px" marginwidth="5px"
			src="list.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>&gif090=<%=Request("gif090")%>">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?gif090=<%=Request("gif090")%>" marginheight="<%=xPix%>" marginwidth="5px">
		</frameset>
		<frameset cols="*,260px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" noresize scrolling="no" src="meisai.asp?hidPhase=999" marginheight="0px" marginwidth="0px">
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
