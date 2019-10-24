<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<%
	'＊＊＊＊＊注意＊＊＊＊＊
	'このサブ画面はgif070にあるものと同じものです by Shido
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
'	if not cfSessionChk then exit sub
	'HTML文作成
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>新規ﾒﾆｭｰ追加</title>
	</head>
	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed" scrolling="auto" src="hed.asp?agstrWkID=<%=Request.QueryString("agstrWkID")%>&agstrWkDate=<%=Request.QueryString("agstrWkDate")%>&selTenpoList=<%=Request.QueryString("selTenpoList")%>&amp;cgbolNew=<%=Request.QueryString("cgbolNew")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp?agstrWkID=<%=Request.QueryString("agstrWkID")%>&agstrWkDate=<%=Request.QueryString("agstrWkDate")%>&selTenpoList=<%=Request.QueryString("selTenpoList")%>&amp;cgbolNew=<%=Request.QueryString("cgbolNew")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?agstrWkID=<%=Request.QueryString("agstrWkID")%>&agstrWkDate=<%=Request.QueryString("agstrWkDate")%>&selTenpoList=<%=Request.QueryString("selTenpoList")%>&amp;cgbolNew=<%=Request.QueryString("cgbolNew")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
	</frameset>
	</html>
<%
End Sub
%>