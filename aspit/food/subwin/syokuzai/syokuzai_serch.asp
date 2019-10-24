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
	<!-- Rev 3.5.15 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材検索</title>
	</head>
	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed" scrolling="auto" 
		src="hed.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&cgstrNohinbiY=<%=Request.QueryString("cgstrNohinbiY")%>&cgstrNohinbiM=<%=Request.QueryString("cgstrNohinbiM")%>&cgstrNohinbiD=<%=Request.QueryString("cgstrNohinbiD")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>&cgintFlg=<%=Request.QueryString("cgintFlg")%>">
		<frame name="fraBody" scrolling="auto" 
		src="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&cgstrNohinbiY=<%=Request.QueryString("cgstrNohinbiY")%>&cgstrNohinbiM=<%=Request.QueryString("cgstrNohinbiM")%>&cgstrNohinbiD=<%=Request.QueryString("cgstrNohinbiD")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>&cgintFlg=<%=Request.QueryString("cgintFlg")%>">
		<frame name="fraBottom" scrolling="auto" 
		src="bottom.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&cgstrNohinbiY=<%=Request.QueryString("cgstrNohinbiY")%>&cgstrNohinbiM=<%=Request.QueryString("cgstrNohinbiM")%>&cgstrNohinbiD=<%=Request.QueryString("cgstrNohinbiD")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>&cgintFlg=<%=Request.QueryString("cgintFlg")%>">
	</frameset>
	</html>
<%
End Sub

%>