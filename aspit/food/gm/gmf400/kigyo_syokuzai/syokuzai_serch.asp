<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名      : syokuzai_seach.asp
'*  版数            : 001
'*  機能概要        : 企業食材検索SUBWINDOW
'*  備考            :
'*  更新履歴        : 2013/06/17 Rev 13.6.17 （新規作成）センターフィー対応(広島駅弁当) by 酒匂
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
	<!-- Rev 13.5.14 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材検索</title>
	</head>
	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed" scrolling="auto" src="hed.asp?cgShiiresakiCd=<%=Request.QueryString("cgShiiresakiCd")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
		<frame name="fraBody" scrolling="auto" src="body.asp?cgShiiresakiCd=<%=Request.QueryString("cgShiiresakiCd")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgShiiresakiCd=<%=Request.QueryString("cgShiiresakiCd")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
	</frameset>
	</html>
<%
End Sub

%>