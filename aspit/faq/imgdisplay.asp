<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : fileupload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ファイル操作
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/10 Rev 9.8.27 新規作成		by M.Iiduka
'*				　: 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>添付画像</title>
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<BODY>
</BODY>
</HTML>
<%

	call asMain

    'データベース接続解除
	call cfCloseDatabase
	
sub asMain()


	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(imgdisplay.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		call asErrorHTML(999)
		exit sub
	end if
	
	Dim xSql
	Dim objRs

	on error resume next

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	
	'拡張子でContentType判定
	Response.ContentType = "image/gif"
		
	xSql = "SELECT 添付ﾌｧｲﾙ as ﾌｧｲﾙ FROM KN_回答 "
	xSql = xSql & "WHERE 問合ID = " & Request("hidID")

	Set objRs = objConn.Execute(xSql)

	Response.BinaryWrite objRs("ﾌｧｲﾙ")	
	Set objRs=nothing

end sub
%>