
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
%>
<html>
<!--Rev 1.0.0 2002/01/23-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>住所検索</title>
</head>
<frameset frameborder="YES" border="0" rows="165px,*,70px"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?hidYubin=<%=Request.QueryString("hidYubin")%>&hidJyusyo=<%=Request.QueryString("hidJyusyo")%>&hidYubinCD=">
	<frame name="fraBody" scrolling="auto" src="body.asp?hidYubin=<%=Request.QueryString("hidYubin")%>&hidJyusyo=<%=Request.QueryString("hidJyusyo")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?hidYubin=<%=Request.QueryString("hidYubin")%>&hidJyusyo=<%=Request.QueryString("hidJyusyo")%>">
</frameset>
</html><%
End Sub
%>