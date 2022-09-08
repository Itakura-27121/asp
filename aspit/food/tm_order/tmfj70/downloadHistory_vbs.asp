<!-- downloadHistory_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : downloadHistory_vbs.asp
'*  機能概要    : アップロード履歴ファイルのダウンロード処理のVBScript
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************

Sub asExecute_DownloadHistory()
'************************************************************************
'*  関数名      : Function asExecute_DownloadHistory()
'*  機能概要    : アップロード履歴ファイルのダウンロード処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim aplngFileType
    Dim apstrFileName
    Dim apstrFilePath
    Dim xstrFileKubun
    
    Call csWriteDebugLog("asExecute_DownloadHistory(downloadHistory_vbs.asp)", "履歴ダウンロード処理")
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName    = apRequestDataMap.GetStr("strLogName")
    apstrShoriId    = apRequestDataMap.GetStr("strShoriId")
    aplngFileType   = apRequestDataMap.GetLng("lngFileType", 1)
    apintResultCode  = G_CON_RESULT_CODE_SUCCESSFUL
    xstrFileKubun = Trim(CStr(Request("hidFileKubun")))
    Call csWriteDebugLog("asExecute_DownloadHistory(downloadHistory_vbs.asp)", "apstrShoriId＝" & apstrShoriId & "，aplngFileType＝" & aplngFileType)
    
    '--------------------------------------------------
    ' ファイル情報取得処理
    '--------------------------------------------------
    If Not afGetFileInfo(aplngFileType, apstrShoriId, apstrFileName, apstrFilePath, xstrFileKubun) Then
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' ダウンロードレスポンス作成
    '--------------------------------------------------
    If apintResultCode  = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateResponse_DownloadHistory(apstrFileName, apstrFilePath)
        'ダウンロード成功時はここで処理終了
        Response.End()
    Else
        Response.Clear()
        Response.ContentType = "application/octet-stream"
        Response.AddHeader "Content-disposition", "attachment; filename="""""
        Response.Status = "503 Service Unavailable"
        apintResultCode  = G_CON_RESULT_CODE_NG
    End If
    
End Sub

Function afGetFileInfo(ByVal vlngFileType, ByVal vstrShoriId, ByRef rstrFileName, ByRef rstrFilePath, ByRef xstrFileKubun)
'************************************************************************
'*  関数名      : Function afGetFileInfo
'*  機能概要    : ファイル名を取得
'*  引数        : ByVal vlngFileType : ファイルタイプ(IN)
'*              : ByVal vstrShoriId  : 処理ID(IN)
'*              : ByRef rstrFileName : ファイル名(OUT)
'*              : ByRef rstrFilePath : ファイルパス(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetFileInfo = False
    
    Set xParameterList = New ParameterList
    'SQL文
	xSql = ""
	xSql = xSql & "SELECT ファイル名"
	 If vlngFileType = 2 Then
		xSql = xSql & "     , バックアップファイルパス"
	Else
		xSql = xSql & "     , エラーファイルパス"
	End If
	xSql = xSql & "  FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF"
	xSql = xSql & " WHERE 処理ID = ?"
	Call xParameterList.AddNumeric(apstrShoriId , 32, 0)
        xSql = xSql & " AND ProgramId =?"
    Call xParameterList.AddVarchar(apstrLogName, 6)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFileInfo(downloadHistory_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrFileName = Trim(CStr(xDBResult.RecordTbl(0, 0)))
        rstrFilePath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\" & Trim(CStr(xDBResult.RecordTbl(1, 0)))
        afGetFileInfo = True
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetFileInfo(downloadHistory_vbs.asp)", "処理対象取得エラー")
        apintResultCode  = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintResultCode  = G_CON_RESULT_CODE_NG
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asCreateResponse_DownloadHistory(ByVal vstrFileName, ByVal vstrFilePath)
'************************************************************************
'*  関数名      : Sub asCreateResponse_DownloadHistory()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : ByVal vstrFileName : ダウンロードファイル名
'*              : ByVal vstrFilePath : ダウンロードファイルパス
'*  備考        : ファイルに直リンクせずダウンロードさせる方法
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim objBASP
    Call csWriteDebugLog("asCreateResponse_DownloadHistory(downloadHistory_vbs.asp)", "ファイル名＝" & vstrFileName & " ／ ファイルパス＝" & vstrFilePath)

On Error Resume Next 'Require For BinaryReadWrite : ダウンロードの為に必要
    Set objBASP = Server.CreateObject("BASP21")
    'HTTPレスポンスの生成
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename= " & vstrFileName
    Response.BinaryWrite objBASP.BinaryRead(vstrFilePath)
    If err <> 0 Then
        Call csWriteErrorLog("asCreateResponse_DownloadHistory(downloadHistory_vbs.asp)", vstrFileName &"ダウンロードレスポンス作成エラー:" & err.Description)
    End If
    Set objBASP = Nothing
End Sub
%>
