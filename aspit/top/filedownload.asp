<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : imageDisplay.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 詳細説明ﾎﾟｯﾌﾟｱｯﾌﾟ画面表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴	  : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内追加  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
<title>添付ファイル表示</title>
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<BODY>
<%
	Dim apintPhase
	Dim apstrErrMsg
	
	call asMain

sub asMain
	

	select case trim(request("hidTypeFlg")) 
	case "1"  
		'画像系→ブラウザ上で表示
		call asDisplayImage
	case "2"
		'PDF→ブラウザ上で表示
		call asDisplayPdf
	case else
		'画像系以外→ダウンロード
		call asDownload
	end select
	


end sub
%>
<%
sub asDisplayImage()
'************************************************************************
'*  関数名　　: asDisplayImage() 
'*  機能概要　: PDF表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴　: 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内追加  by 大庭
'************************************************************************

	Dim xSql
	Dim objRs
	
	on error resume next

	'データベース接続
	call cfConnectDatabase

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	
	Response.ContentType = "image/gif"
	
	select case trim(request("hidTableKbn"))
	case "1" 'MP_お知らせ

		xSql = "SELECT 添付ファイル FROM MP_お知らせ "
		xSql = xSql & "WHERE 投稿番号='" &  trim(request("hidTokoNo")) & "'"
		
	end select
	
	Set objRs = objConn.Execute(xSql)

	Response.BinaryWrite objRs("添付ファイル")	
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
sub asDisplayPdf()
'************************************************************************
'*  関数名　　: asDisplayPdf() 
'*  機能概要　: PDF表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴　: 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内追加  by 大庭
'************************************************************************

	Dim xSql
	Dim objRs
	
	on error resume next

	'データベース接続
	call cfConnectDatabase

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	
	Response.ContentType = "Application/pdf"
	
	select case trim(request("hidTableKbn"))
	case "1" 'MP_お知らせ

		xSql = "SELECT 添付ファイル FROM MP_お知らせ "
		xSql = xSql & "WHERE 投稿番号='" &  trim(request("hidTokoNo")) & "'"
		
	
	
	end select

	Set objRs = objConn.Execute(xSql)

	Response.BinaryWrite objRs("添付ファイル")	
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
sub asDownload()
'************************************************************************
'*  関数名　　: asDownload() 
'*  機能概要　: ダウンロード
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴　: 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内追加  by 大庭
'************************************************************************
Dim FileNm			'ダウンロード対象ファイル名
Dim Buffer
Dim FSO				'FileSystemObject
Dim xSql
Dim baspobj
Dim xFileName

	on error resume next

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase

	select case trim(request("hidTableKbn"))
	case "1" 'MP_お知らせ

		xSql = "SELECT 添付ファイル,ﾌｧｲﾙ名1K as ﾌｧｲﾙ名 FROM MP_お知らせ "
		xSql = xSql & "WHERE 投稿番号='" &  trim(request("hidTokoNo")) & "'"
		
	
	
	end select

	Set objRs = objConn.Execute(xSql)

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	xFileName = objRs("ﾌｧｲﾙ名")
	set baspobj = Server.CreateObject("BASP21")
	
	Response.ContentType = "application/octet-stream;name=" & xFileName
	Response.AddHeader "Content-Disposition","attachment;filename=" & xFileName
	Response.AddHeader "Content-Length", ubound(objRs("添付ファイル"))+1
	Response.BinaryWrite objRs("添付ファイル")	
	Response.Flush
	Response.End
	
	set baspobj=nothing
	Set objRs=nothing
	
	'データベース接続解除
	call cfCloseDatabase
	
%>
<body onload="parent.window.close()">
</BODY>
</HTML>	
<%	


end sub
%>