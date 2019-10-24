<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : tenpo_serch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/12/24 Ver 8.12.24 新規作成 by M.Iiduka
'************************************************************************
%>
<!-- Revision 8.12.24 -->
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
	<frame name="fraHed" scrolling="auto" src="hed.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>">
</frameset>
</html><%
End Sub
%>