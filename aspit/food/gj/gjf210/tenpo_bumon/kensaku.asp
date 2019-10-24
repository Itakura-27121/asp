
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
	<frame name="fraHed" scrolling="auto" src="hed.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&selEigyo=<%=Request.QueryString("selEigyo")%>&selHaisoG=<%=Request.QueryString("selHaisoG")%>&selHaisoR=<%=Request.QueryString("selHaisoR")%>&selBaseDate=<%=Request.QueryString("selNohinbi")%>&selTenpoBumon=<%=Request.QueryString("selTenpoBumon")%>&selKSyokuzai=<%=Request.QueryString("selKSyokuzai")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&selEigyo=<%=Request.QueryString("selEigyo")%>&selHaisoG=<%=Request.QueryString("selHaisoG")%>&selHaisoR=<%=Request.QueryString("selHaisoR")%>&selBaseDate=<%=Request.QueryString("selNohinbi")%>&selTenpoBumon=<%=Request.QueryString("selTenpoBumon")%>&selKSyokuzai=<%=Request.QueryString("selKSyokuzai")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&selEigyo=<%=Request.QueryString("selEigyo")%>&selHaisoG=<%=Request.QueryString("selHaisoG")%>&selHaisoR=<%=Request.QueryString("selHaisoR")%>&selBaseDate=<%=Request.QueryString("selNohinbi")%>&selTenpoBumon=<%=Request.QueryString("selTenpoBumon")%>&selKSyokuzai=<%=Request.QueryString("selKSyokuzai")%>">
</frameset>
</html>
<%
End Sub
%>