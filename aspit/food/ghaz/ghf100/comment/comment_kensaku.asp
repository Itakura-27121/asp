<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : comment_kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 引継ぎ情報画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = ORDER_STYLESHEET %>">
<script src="../../../common/javascript/jquery.js"></script>
<script src="../../../common/javascript/tablet.js"></script>
<script Language="JavaScript">
<!--
//-->
</script>
</head>

<%
	Call asMain()

Sub asMain

	'引渡データ変換
	apstrSessionID = SESSION.SessionID
	apstrWkTime = request("hidWkTime")
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = request("hidTenpoCd")
	aplngBumonCd = request("hidBumonCd")
	apHC_ShiireCd = request("hidShiireCd")
	apHC_HaisoPtnCd = request("hidHaisoPtnCd")
	apHC_NouhinKbn = request("hidNouhinKbn")

	if Not(cfConnectDatabase) then exit sub	'DB接続

	'選択内容情報取得
	if Not(afGetSentakuNaiyo) then exit sub	
	
	'DB切断
	Call cfCloseDatabase
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
Dim xIdx
%>
<!--HTML本文開始-->
<body>

	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr><td>
	<!--情報-->
		<table WIDTH="300px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">

		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="80px" nowrap>
				<font color="white">店舗名</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<% = apstrSentakuNaiyoTbl(0,0) %></td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="80px" nowrap>
				<font color="white">部門名</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<%if apstrSentakuNaiyoTbl(1,0) <> "" then%>
					<% = apstrSentakuNaiyoTbl(1,0) %>
				<%else%>
					&nbsp;
				<%end if%>
			</td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="80px" nowrap>
				<font color="white">仕入先名</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<% = apstrSentakuNaiyoTbl(2,0) %></td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="80px" nowrap>
				<font color="white">配送パターン</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<% = apstrSentakuNaiyoTbl(3,0) %></td></tr>
	</tr></td></table>

</body>

<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>

</html>
<%
End Sub
%>
