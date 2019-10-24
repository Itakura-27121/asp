<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/quaritycommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : service/detail.asp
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
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<title>品質管理代行サービス：詳細説明～<%=request("hidNm")%>～</title>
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
	
	'拡張子判定
	select case UCase(trim(request("hidType")))
	case "JPG","GIF"
		'JPG,GIFなど→別ASPにて画像読込
		%>
		<IMG SRC="imgDisplay.asp?hidType=<%=request("hidType")%>&hidDaiCd=<%=request("hidDaiCd")%>&hidChuCd=<%=request("hidChuCd")%>&hidSyoCd=<%=request("hidSyoCd")%>">
		</BODY>
		</HTML>	
		<%	
	case "pdf","PDF"
		'PDF表示
		call asDisplayPdf
	case else
		'ダウンロード
		call asDownload
	end select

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
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	
	Response.ContentType = "Application/pdf"
	
	select case trim(request("hidDaiCd"))
	case "99999"
		
		'セミナーリンク
		xSql = "SELECT ファイル FROM BZ_品質管理ｾﾐﾅｰ案内 "
		xSql = xSql & "WHERE 管理CD=" & request("hidSyoCd")
	
	case "0"
	
		'小分類リンク
		xSql = "SELECT ファイル FROM M_品質管理小分類 "
		xSql = xSql & "WHERE 小分類CD=" & request("hidSyoCd")
		
	case else
	
		'中分類リンク
		xSql = "SELECT ファイル FROM M_品質管理中分類 "
		xSql = xSql & "WHERE 中分類CD=" & request("hidChuCd") 
		xSql = xSql & "  AND 大分類CD=" & request("hidDaiCd")
	
	end select

	Set objRs = objConn.Execute(xSql)

	Response.BinaryWrite objRs("ファイル")	
	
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

	select case trim(request("hidDaiCd"))
	case "99999"
		
		'セミナーリンク
		xSql = "SELECT ファイル FROM BZ_品質管理ｾﾐﾅｰ案内 "
		xSql = xSql & "WHERE 管理CD=" & request("hidSyoCd")
	
	case "0"
	
		'小分類リンク
		xSql = "SELECT ファイル FROM M_品質管理小分類 "
		xSql = xSql & "WHERE 小分類CD=" & request("hidSyoCd")
		
	case else
	
		'中分類リンク
		xSql = "SELECT ファイル FROM M_品質管理中分類 "
		xSql = xSql & "WHERE 中分類CD=" & request("hidChuCd") 
		xSql = xSql & "  AND 大分類CD=" & request("hidDaiCd")
	
	end select

	Set objRs = objConn.Execute(xSql)

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	xFileName = request("hidNm") & "." & UCase(trim(request("hidType")))
	set baspobj = Server.CreateObject("BASP21")
	Response.ContentType = "application/octet-stream;name=" & xFileName
	Response.AddHeader "Content-Disposition","attachment;filename=" & xFileName
	Response.AddHeader "Content-Length", ubound(objRs("ファイル"))+1
	Response.BinaryWrite objRs("ファイル")	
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