<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../food/common/include.asp"-->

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
<title>企業検索</title>
</head>
<frameset frameborder="YES" border="0" rows="120,*,70"> 
	<frame name="fraHeadK" scrolling="auto" src="head_kigyo.asp?selKigyo=<%=Session("ComCD")%>">
	<frame name="fraBodyK" scrolling="auto" src="body_kigyo.asp?selKigyo=<%=Session("ComCD")%>">
	<frame name="fraBottomK" scrolling="auto" src="bottom_kigyo.asp?selKigyo=<%=Session("ComCD")%>">
</frameset>
</html><%
End Sub
%>