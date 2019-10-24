
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<%
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
%>
<html>
<!--Revision 8.12.15 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メーカー選択</title>
</head>
<frameset frameborder="YES" border="0" rows="110,*,70"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?hidGyosyaCd=<%=Request.QueryString("hidGyosyaCd")%>&txtMakerNm=<%=Request.QueryString("txtMakerNm")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp">
</frameset>
</html><%
End Sub
%>