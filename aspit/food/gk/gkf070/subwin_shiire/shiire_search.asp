<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : shiire_search.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: 優先出力CD（仕入先CD/自社仕入先CD）の切替機能付き
'*  　　　　　　　:
'*  更新履歴　　　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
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
	<title>仕入先検索</title>
	</head>
	<frameset frameborder="YES" border="0" rows="185,*,70"> 
		<frame name="frahead" scrolling="auto" src="head.asp?selShiire=<%=Request.QueryString("selShiire")%>&hidSort=<%=request("hidSort")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp?selShiire=<%=Request.QueryString("selShiire")%>&hidSort=<%=request("hidSort")%>">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?selShiire=<%=Request.QueryString("selShiire")%>&hidSort=<%=request("hidSort")%>">
	</frameset>
	</html>
<%
End Sub
%>