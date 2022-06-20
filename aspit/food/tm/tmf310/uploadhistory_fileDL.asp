<%@ Language=VBScript %>
<% Option Explicit %>
<!-- uploadhistory_fileDL.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->

<%
'************************************************************************
'*  ファイル名　  : uploadhistory_fileDL.asp
'*  機能概要　　　: アップロード履歴用のファイルのダウンロード処理
'*  備考　　　　　:
'*  更新履歴      : Rev 13.5.30 新規作成 by tamura
'*                : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	'■変数宣言
	Dim apstrLogName	'ログ出力用名称
	Dim xParameterList
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xFileName
	Dim xFilePath
	'引継値保持用変数
	Dim xstrShoriID		'処理ID
	Dim xstrFileKubun	'ファイル区分(1:バックアップファイル、2:エラーファイル)
	
'リリース時にコメント解除
'On Error Resume Next
	
	'引継値の取得
	xstrShoriID   = Trim(CStr(Request("hidShoriID")))
	xstrFileKubun = Trim(CStr(Request("hidFileKubun")))
	apstrLogName  = cfRequestToCStr("hidLogName")
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' ファイル情報取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList	
	
	xSql = ""
	xSql = xSql & "SELECT 送信ﾌｧｲﾙ名"
	If xstrFileKubun = "1" Then
		xSql = xSql & "     , ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名"
	Else
		xSql = xSql & "     , ｴﾗｰﾌｧｲﾙ名"
	End If
	xSql = xSql & "  FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ"
	xSql = xSql & " WHERE 処理ID = " & xstrShoriID
	Call xParameterList.AddNumeric(xstrShoriID, 32, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql,xParameterList,xTempCnt, xTempTbl,"afGetWkTanituData(uploadhistory_fileDL.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG, SQL_DATA_NONE
			Call cfCloseDatabase
			Response.Clear()
			Response.End()
	End Select
	
	'取得ﾌｧｲﾙﾊﾟｽ
	xFileName = Trim(CStr(xTempTbl(0, 0)))
	If xstrFileKubun = "2" Then
		xFileName = "err_" & xFileName
	End If
	xFilePath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\" & Trim(CStr(xTempTbl(1, 0)))
	
	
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim objBASP
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=" & CSV_FILENAME
	Response.BinaryWrite objBASP.BinaryRead(xFilePath)
	Set objBASP = Nothing
	Response.End()
End Sub
%>

