<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: siiremulti_search.asp
'*  版数		: 001
'*  機能概要	: 仕入先検索ﾎﾞｯｸｽ【ﾏﾙﾁｾﾚｸﾄ対応】
'*  備考		:
'*  更新履歴	: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<%
	'メイン
	Call asMain

Sub asMain()
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	
'HTML文作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>仕入先検索</title>
</head>
	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed" scrolling="auto" src="hed.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>">
	</frameset>
</html>
<%
End Sub
%>