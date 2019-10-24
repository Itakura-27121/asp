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
'*  ファイル名　  : filedownload.asp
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
<title>添付ファイル</title>
</head>

<BODY>
<%
	Dim apintPhase
	Dim apstrErrMsg
	
	call asMain()
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	if CStr(Request("hidOldFlg")) = "1" then '【旧形式】
		'ダウンロード
		call asDownloadOld
	else                                     '【新形式】
		'【画像形式】
		if CStr(request("hidImageFlg")) = "1" then
			'JPG,GIFなど→別ASPにて画像読込
			%>
			<IMG SRC="imgDisplay.asp?hidSessionId=<%=Request("hidSessionId")%>&hidCreateDate=<%=Request("hidCreateDate")%>&hidToukouNo=<%=Request("hidToukouNo")%>&hidGamenFlg=<%=Request("hidGamenFlg")%>">
			</BODY>
			</HTML>	
			<%
		else
			'【PDF形式】
			if CStr(request("hidPdfFlg")) = "1" then
				'PDF表示
				call asDisplayPdf
			else
			'【その他】
				'ダウンロード
				call asDownload
			end if
		end if

	end if

end sub

sub asDisplayPdf()
'************************************************************************
'*  関数名　　: asDisplayPdf() 
'*  機能概要　: PDF表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	Dim xSql
	Dim objRs
	
	on error resume next

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(filedownload.asp):データベース接続エラー " &  err.Description, "Error","inf")
		exit sub
	end if

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	
	Response.ContentType = "Application/pdf"
	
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
	
	'データベース接続解除
	call cfCloseDatabase	
%>
<BODY>
</BODY>
</HTML>
<%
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
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim FileNm			'ダウンロード対象ファイル名
Dim Buffer
Dim FSO				'FileSystemObject
Dim xSql
Dim baspobj
Dim xFileName

	on error resume next

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(filedownload.asp):データベース接続エラー " &  err.Description, "Error","inf")
		exit sub
	end if

	if CStr(Request("hidGamenFlg")) = "0" then
		xSql = "SELECT 添付ファイル ファイル FROM MP_お知らせ "
		xSql = xSql & "WHERE 投稿番号='" & Request("hidToukouNo") & "' "
	else
		xSql = "SELECT ファイル "
		xSql = xSql & "FROM WM_ファイルアップロード "
		xSql = xSql & "WHERE SESSIONID = '" & Request("hidSessionId") & "' AND 作成日時 = '" & Request("hidCreateDate") & "'"
	end if
	
	Set objRs = objConn.Execute(xSql)

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	xFileName = request("hidFileNm")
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
<BODY>
</BODY>
</HTML>
<%
end sub
%>
<%
sub asDownloadOld()
'************************************************************************
'*  関数名　　: asDownloadOld() 
'*  機能概要　: ダウンロード
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim FileReal        'ダウンロード対象ファイル名(実体)
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	Set objBASP = Server.CreateObject("BASP21")
	ReadDirectory = OSI_FILE_DIR
	FileNm = Request("hidFileNmOld")
	FileReal = Request("hidFileRealOld")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileReal)

	Response.ContentType = "application/octet-stream;name=" & FileNm
	Response.AddHeader "Content-Disposition","attachment;filename=" & FileNm
	Response.BinaryWrite Buffer
	
	Response.Flush
	Response.End
	set baspobj=nothing
%>
<BODY>
</BODY>
</HTML>
<%
end sub
%>
