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
'*  ファイル名      : kigyo_search.asp
'*  版数            : 001
'*  機能概要        : 企業検索サブウィンドウを表示
'*  備考            :
'*  更新履歴        : 2006/09/20 Ver 6.9.20 SQL書き換え版  by T.Yoshimura
'*  　　　　　　　　: Rev 11.6.20 引継項目に営業所CDを追加 by 神田
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>企業検索</title>
</head>

<%
	
	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
%>
<frameset frameborder="YES" border="0" rows="150,*,70"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&hidEigyoCd=<%=Request.QueryString("hidEigyoCd")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&hidEigyoCd=<%=Request.QueryString("hidEigyoCd")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&hidEigyoCd=<%=Request.QueryString("hidEigyoCd")%>">
</frameset>
</html>
<%
End Sub
%>