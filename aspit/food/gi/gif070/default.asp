<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision : 21.10.29 -->

<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2002/05/10 Rev 1.0.1 検索部の画面調節  by 宮城
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>予約入力(ﾒﾆｭｰ)</title>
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

	SESSION("PROCID") = "GIF070"	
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
		xPix = "15px"
	end if
	%>
	<frameset rows="102px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,342px,103px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="auto" marginheight="7px" marginwidth="5px"
			src="list.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" marginheight="<%=xPix%>" marginwidth="5px"
			src="command.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>&gif090=<%=Request("gif090")%>">
		</frameset>
		<frameset cols="*,265px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" noresize scrolling="auto" marginheight="0px" marginwidth="0px" 
			src="../null.asp">
			<!--詳細部分のファイル指定(下右)-->
			<frame name="fraSyosai" scrolling="auto" marginheight="5px" marginwidth="5px"
			src="syosai.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>">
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
