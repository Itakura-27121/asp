
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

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
<title>店舗検索</title>
</head>
<frameset frameborder="YES" border="0" rows="150,*,70"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrEigyo=<%=Request.QueryString("apstrEigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrEigyo=<%=Request.QueryString("apstrEigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrEigyo=<%=Request.QueryString("apstrEigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>">
</frameset>
</html><%
End Sub
%>