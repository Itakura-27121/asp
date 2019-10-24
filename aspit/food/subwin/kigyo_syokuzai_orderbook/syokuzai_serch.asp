<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名      : syokuzai_seach.asp
'*  版数            : 001
'*  機能概要        : 企業食材検索SUBWINDOW(オーダブック(食材指定):GMFA20用) 
'*  備考            :
'*  更新履歴        : Rev 13.5.14 Ver 001 版数を001とする by 佐藤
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
	<frameset frameborder="YES" border="0" rows="230,*,70"> 
		<frame name="fraHed" scrolling="auto" src="hed.asp?cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
		<frame name="fraBody" scrolling="auto" src="body.asp?cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
	</frameset>
	</html>
<%
End Sub

%>