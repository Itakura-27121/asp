<%@ Language=VBScript %>
<% Option Explicit %>
<!-- download_fileDL.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->

<%
'************************************************************************
'*  ファイル名　  : download_fileDL.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ファイルのダウンロードダイアログを開く
'*  備考　　　　　:
'*  更新履歴	  : Rev11.11.25 新規作成 by 高木
'*                : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	'■変数宣言
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xFileName
	Dim xFilePath
	'引継値保持用変数
	Dim xstrSessionId		'セッションID
	Dim xstrWorkDateTime	'作成日時
	
	'引継値の取得
	xstrSessionId    = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime = Trim(CStr(Request("hidWorkDateTime")))
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
	'ファイル名取得
	xSql = ""
	xSql = xSql & "SELECT 保存先ﾊﾟｽ"
	xSql = xSql & "     , ﾌｧｲﾙ名"
	xSql = xSql & "  FROM WT_処理状況2"
	xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xstrWorkDateTime & "'"
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "(file_download.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call cfCloseDatabase
			Response.End()
	End Select
	xFileName = xTempTbl(1, 0)
	If Right(xTempTbl(1, 0), 1) = "\" Then
		xFilePath = xTempTbl(0, 0) & xTempTbl(1, 0)
	Else
		xFilePath = xTempTbl(0, 0) & "\" & xTempTbl(1, 0)
	End If
			
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
			
	'--------------------------------------------------
	' レスポンス生成
	'--------------------------------------------------
	Call asFileDownloadResponse(xFileName, xFilePath)
	
%>

<%
Sub asFileDownloadResponse(xFileName, xFilePath)
'************************************************************************
'*  関数名		: Sub asFileDownloadResponse() 
'*  機能概要	: ファイルダウンロードのHTMLレスポンスを生成する
'*  引数		: xFileName：ファイル名
'*				: xFilePath：ファイルパス
'*  備考		: 
'*  更新履歴	: Rev11.11.25 新規作成 by 高木
'************************************************************************
	Dim objBASP
	Set objBASP = Server.CreateObject("BASP21")
	'HTMLレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=""" & CSV_FILENAME & """"
	Response.BinaryWrite objBASP.BinaryRead(xFilePath)
	Set objBASP = Nothing
	Response.End()
End Sub
%>

