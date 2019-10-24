
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : tenpo_serch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
%>

<%
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	
	'HTML文作成
%>

<html>
<!-- Revision 12.11.15 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗検索</title>
</head>

<frameset frameborder="YES" border="0" rows="150,*,80"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>">
	<frame name="fraBody" scrolling="auto" src="../../null.asp">
	<frame name="fraBottom" scrolling="auto" src="../../null.asp">
</frameset>
</html><%
End Sub
%>

