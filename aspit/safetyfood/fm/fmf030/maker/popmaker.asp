
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->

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
<title>メーカー選択</title>
</head>
<frameset frameborder="YES" border="0" rows="110,*,70"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?txtMakerNm=<%=Request.QueryString("txtMakerNm")%>&hidKbn=<%=Request.QueryString("hidKbn")%>">
	<frame name="fraBody" scrolling="auto" src="../../fmf050/maker/body.asp?txtMakerNm=<%=Request.QueryString("txtMakerNm")%>&hidKbn=<%=Request.QueryString("hidKbn")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?txtMakerNm=<%=Request.QueryString("txtMakerNm")%>">
</frameset>
</html><%
End Sub
%>