<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: siire_serch.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.1.18 新規作成 by 神田
'************************************************************************
%>

<%
	'メイン
	Call asMain

Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'HTML文作成%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>仕入先検索</title>
	</head>
	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed"    scrolling="auto" src="hed.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>">
		<frame name="fraBody"   scrolling="auto" src="../null.asp">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>">
	</frameset>
	</html>
<%
End Sub
%>