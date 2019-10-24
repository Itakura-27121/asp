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
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>検索</title>
</head>
<frameset frameborder="YES" border="0" rows="170,*,70"> 
	<frame name="fraHed" scrolling="auto" src="sub_search_hed.asp?selKigyo=<%=Request.QueryString("selKigyo")%>">
	<frame name="fraBody" scrolling="auto" src="sub_search_body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>">
	<frame name="fraBottom" scrolling="auto" src="sub_search_bottom.asp?selKigyo=<%=Request.QueryString("selKigyo")%>">
</frameset>
</html><%
End Sub
%>