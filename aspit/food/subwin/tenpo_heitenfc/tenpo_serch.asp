
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : tenpo_serch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/03/02 Ver 9.3.2 引数apstrMultiFlg、apstrNoselectValueの追加 by 大庭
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
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗検索</title>
</head>
<frameset frameborder="YES" border="0" rows="150,*,70"> 
	<frame name="fraHed" scrolling="auto" 
	src="hed.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFlg=<%=Request.QueryString("apstrFlg")%>&apstrTenpoKbn=<%=Request.QueryString("apstrTenpoKbn")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrMultiFlg=<%=Request.QueryString("apstrMultiFlg")%>&apstrNoselectValue=<%=Request.QueryString("apstrNoselectValue")%>">
	<frame name="fraBody" scrolling="auto" 
	src="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFlg=<%=Request.QueryString("apstrFlg")%>&apstrTenpoKbn=<%=Request.QueryString("apstrTenpoKbn")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrMultiFlg=<%=Request.QueryString("apstrMultiFlg")%>&apstrNoselectValue=<%=Request.QueryString("apstrNoselectValue")%>">
	<frame name="fraBottom" scrolling="auto" 
	src="bottom.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFlg=<%=Request.QueryString("apstrFlg")%>&apstrTenpoKbn=<%=Request.QueryString("apstrTenpoKbn")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrMultiFlg=<%=Request.QueryString("apstrMultiFlg")%>&apstrNoselectValue=<%=Request.QueryString("apstrNoselectValue")%>">
</frameset>
</html><%
End Sub
%>