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
'*  更新履歴　　  : 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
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

	'セッションチェック
	if not cfPortalSessionChk then exit sub

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(imgdisplay.asp):データベース接続エラー " &  err.Description, "Error","inf")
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
		
	if CStr(Request("hidGamenFlg")) = "0" then
		xSql = "SELECT 添付ファイル ファイル FROM MP_お知らせ "
		xSql = xSql & "WHERE 投稿番号='" & Request("hidToukouNo") & "' "
	else
		xSql = "SELECT ファイル "
		xSql = xSql & "FROM WM_ファイルアップロード "
		xSql = xSql & "WHERE SESSIONID = '" & Request("hidSessionId") & "' AND 作成日時 = '" & Request("hidCreateDate") & "'"
	end if

	Set objRs = objConn.Execute(xSql)

	Response.BinaryWrite objRs("ファイル")	
	Set objRs=nothing

end sub
%>