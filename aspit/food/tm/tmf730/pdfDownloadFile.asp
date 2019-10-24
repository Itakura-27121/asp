<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : pdfDownloadFile.asp
'*  機能概要    : アップロード履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	
	'POSTされた値を取得
	apstrLogName	= cfRequestToCStr("hidLogName")
	apstrFileName	= cfRequestToCStr("hidDLName") & ".zip"
	apstrFilePath	= RPT_OUTPUT_PATH & "\" & cfRequestToCStr("hidZipFile")
	apstrFileName	= Replace(apstrFileName, "\", "")
	apstrFileName	= Replace(apstrFileName, "/", "")
	apstrFileName	= Replace(apstrFileName, ":", "")
	apstrFileName	= Replace(apstrFileName, "*", "")
	apstrFileName	= Replace(apstrFileName, "?", "")
	apstrFileName	= Replace(apstrFileName, """", "")
	apstrFileName	= Replace(apstrFileName, "<", "")
	apstrFileName	= Replace(apstrFileName, ">", "")
	apstrFileName	= Replace(apstrFileName, "|", "")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' ダウンロードレスポンス作成
	'--------------------------------------------------
	Call asCreateDownloadResponse()

Sub asCreateDownloadResponse()
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim objBASP
	Call csOutputLogDebug("asCreateDownloadResponse(pdfDownloadFile.asp)", "apstrFileName＝" & apstrFileName & vbCrLf _
						& "apstrFilePath＝" & apstrFilePath, apblnConst_DebugMode)
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & apstrFileName & """"
	Response.BinaryWrite objBASP.BinaryRead(apstrFilePath)
	Set objBASP = Nothing
	Response.End()
End Sub
%>
