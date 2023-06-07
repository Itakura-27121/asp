<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名  : syokuzai_serch.asp
'*  機能概要    : フレームを表示
'*  備考        :
'*  更新履歴    : Rev 23.6.5   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************
%>

<%
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
'	if not cfSessionChk then exit sub
	'HTML文作成
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>業者食材検索</title>
	</head>
	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed" scrolling="auto" src="hed.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrDate=<%=Request.QueryString("cgstrDate")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrDate=<%=Request.QueryString("cgstrDate")%>">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrDate=<%=Request.QueryString("cgstrDate")%>">
	</frameset>
	</html>
<%
End Sub
%>