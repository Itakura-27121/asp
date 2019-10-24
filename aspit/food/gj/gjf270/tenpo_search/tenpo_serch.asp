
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
	<frame name="fraHed" scrolling="auto" src="hed.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&selTenpo=<%=Request.QueryString("selTenpo")%>&selEigyousho=<%=Request.QueryString("selEigyousho")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&selTenpo=<%=Request.QueryString("selTenpo")%>&selEigyousho=<%=Request.QueryString("selEigyousho")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&selTenpo=<%=Request.QueryString("selTenpo")%>&selEigyousho=<%=Request.QueryString("selEigyousho")%>">
</frameset>
</html><%
End Sub
%>