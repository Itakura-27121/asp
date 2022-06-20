<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tsf280/include_default.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadHistory_downloadFile.asp
'*  機能概要    : アップロード履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	'■変数宣言
	Dim apstrShoriId
	Dim apintFileType
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	
	'POSTされた値を取得
	agstrLogName		= cfRequestToCStr("hidLogName")
	apstrShoriId		= cfRequestToCStr("hidShoriId")
	apintFileType		= cfRequestToCLng("hidFileType", P_CON_DOWNLOAD_FILE_BACKUP)
	aplngErrorCode     = G_CON_RESULT_CODE_SUCCESSFUL
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
	
	'--------------------------------------------------
	' ファイル情報取得処理
	'--------------------------------------------------
	If Not(afGetFile()) Then
        Call asInitialize_Default()
		Response.End
	End If
	
	'--------------------------------------------------
	' ダウンロードレスポンス作成
	'--------------------------------------------------
    If aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL Then
    	Call asCreateDownloadResponse()
	End If

Function afGetFile()
'************************************************************************
'*  関数名      : Function afGetFile
'*  機能概要    : ファイル情報取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult
	
	afGetFile = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	If apintFileType = P_CON_DOWNLOAD_FILE_RESULT Then
		xSql = xSql & " 'result_' + [処理対象ﾌｧｲﾙ名]"
		xSql = xSql & ",[更新結果ﾌｧｲﾙ名]"
	Else
		xSql = xSql & " [処理対象ﾌｧｲﾙ名]"
		xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"
	End If
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入データ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [処理ID] = ?"
	Call xParameterList.AddNumeric(apstrShoriId, 32, 0)	'処理ID:Numeric(32, 0)
	'SQL実行

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFile(uploadHistory_downloadFile.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
		apstrFileName = Trim(CStr(xDBResult.RecordTbl(0, 0)))
		apstrFilePath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\TSP290\" & Trim(CStr(xDBResult.RecordTbl(1, 0)))
		afGetFile = True

    Case SQL_DATA_NONE
		aplngErrorCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select

	Set xParameterList = Nothing
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Function

Sub asCreateDownloadResponse()
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim objBASP
    On Error Resume Next
	Call csOutputLogDebug("asCreateDownloadResponse(uploadHistory_downloadFile.asp)", "apstrFileName＝" & apstrFileName & vbCrLf _
						& "apstrFilePath＝" & apstrFilePath, agblnDebugMode)
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & CSV_FILENAME & """"
	Response.BinaryWrite objBASP.BinaryRead(apstrFilePath)
	Set objBASP = Nothing
	Response.End()
End Sub
%>
