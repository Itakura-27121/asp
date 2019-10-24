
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
<title>従業員検索</title>
</head>
<frameset frameborder="YES" border="0" rows="170,*,65"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&aplngKigyo=<%=Request.QueryString("aplngKigyo")%>&apKbn=<%=Request.QueryString("apKbn")%>&hidDate=<%=Request.QueryString("hidDate")%>&apstrId=<%=Request.QueryString("apstrId")%>&apstrCd=<%=Request.QueryString("apstrCd")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp">
</frameset>
</html><%
End Sub
%>