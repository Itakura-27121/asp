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
	<title>食材検索</title>
	<!-- Revision 6.2.28 -->
	</head>
	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed" scrolling="auto" src="hed.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>&amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>&amp;cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>&amp;cgstrHaisoPatternCd=<%=Request.QueryString("cgstrHaisoPatternCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%> &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%> &amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%> &amp;cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%> &amp;cgstrHaisoPatternCd=<%=Request.QueryString("cgstrHaisoPatternCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>   &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>   &amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>   &amp;cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>   &amp;cgstrHaisoPatternCd=<%=Request.QueryString("cgstrHaisoPatternCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
	</frameset>
	</html>
<%
End Sub

%>