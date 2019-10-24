<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
%>
	<html>
	<!-- Rev 11.12.20 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材検索</title>
	</head>
	<frameset frameborder="YES" border="0" rows="173,*,70"> 
		<frame name="fraHed" scrolling="auto" src="hed.asp?cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
		<frame name="fraBody" scrolling="auto" src="body.asp?cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgstrProc=<%=Request.QueryString("cgstrProc")%>;">
	</frameset>
	</html>
<%
End Sub

%>