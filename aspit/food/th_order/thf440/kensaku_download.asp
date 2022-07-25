<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf440/include_default.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensaku_download.asp
'*  機能概要    : ダウンロード用ファイル(submit)
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap  = New RequestDataMap
    agstrLogName          = apRequestDataMap.GetStr("hidFileDownload_LogName")
    aplngDownloadShoriId  = apRequestDataMap.GetLng("hidFileDownload_ShoriID",0)
    aplngDownloadFileKubun = apRequestDataMap.GetLng("hidFileDownload_FileKubun",P_CON_FILE_KUBUN_BKUP)
    aplngResultCode      = G_CON_RESULT_CODE_NG    

    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------
    ' ダウンロード処理
    '--------------------------------------------------

    Set apRequestDataMap = Nothing
    Call asCreateDownloadResponse(apstrDownloadFileName,apstrDownloadFilePass)


Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetFileInfo() Then
        Exit Sub
    End If
    
End Sub


Function afGetFileInfo()
'************************************************************************
'*  関数名      : Function afGetFileInfo
'*  機能概要    : ダウンロード用のファイルパスとファイル名称を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
Const IDX_KIGYO_CODE = 0
Const IDX_FILE_NAME = 1
Dim xSql
Dim xParameterList
Dim xMeisaiDBResult            '明細表示用のDBResult

    afGetFileInfo = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
	xSql = xSql & "SELECT   企業CD "
    If aplngDownloadFileKubun = P_CON_FILE_KUBUN_BKUP Then
	    xSql = xSql & "       , ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名 "
    Else
	    xSql = xSql & "       , ｴﾗｰﾌｧｲﾙ名 "
    End If
	xSql = xSql & "  FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ"
	xSql = xSql & " WHERE 処理ID = ?"
    Call xParameterList.AddNumeric(aplngDownloadShoriId, 32, 0)      '処理ID, numeric(32, 0)
    
    Set xMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFileInfo(kensakuLoad_meisai.asp)")
    Select Case xMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    apstrDownloadFileName = xMeisaiDBResult.RecordTbl(IDX_FILE_NAME, 0)

    apstrDownloadFilePass = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) 
    apstrDownloadFilePass = apstrDownloadFilePass & "\THP450"
    apstrDownloadFilePass = apstrDownloadFilePass & "\" & Right("0000000" & xMeisaiDBResult.RecordTbl(IDX_KIGYO_CODE, 0),8)
    apstrDownloadFilePass = apstrDownloadFilePass & "\" & apstrDownloadFileName

    afGetFileInfo = True
    
End Function


Sub asCreateDownloadResponse(ByVal vstrFileName, ByVal vstrFilePath)
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : ByVal vstrFileName : ダウンロードファイル名
'*              : ByVal vstrFilePath : ダウンロードファイルパス
'*  備考        : ファイルに直リンクせずダウンロードさせる方法
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim objBASP
    On Error Resume Next
    Call csWriteDebugLog("asCreateDownloadResponse(kensakuAjax_sample.asp)", "ファイル名＝" & vstrFileName & " ／ ファイルパス＝" & vstrFilePath)

    Set objBASP = Server.CreateObject("BASP21")
    'HTTPレスポンスの生成
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=" & vstrFileName
    Response.BinaryWrite objBASP.BinaryRead(vstrFilePath)
    Set objBASP = Nothing
    Response.End()
End Sub
%>
