<%@ Language=VBScript %>
<% Option Explicit %>
<!-- file_download.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<%
'************************************************************************
'*	ファイル名		: file_download.asp
'*	機能概要		: 見積入力：ファイルのダウンロードダイアログを開く
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim objBASP
Dim xFileName
Dim xDownloadFileName
Dim xFilePath
Dim xSysTime
Dim xWkTime

	Set objBASP = Server.CreateObject("BASP21")
	
	xFileName = Trim(CStr(Request("hidFileName")))
	xFilePath = RPT_OUTPUT_PATH & "\" & xFileName
	xDownloadFileName = Trim(CStr(Request("hidDownloadFileName")))
	
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & xDownloadFileName & """"
	Response.BinaryWrite objBASP.BinaryRead(xFilePath)
	
	Set objBASP = Nothing
	
	Response.End()
%>
