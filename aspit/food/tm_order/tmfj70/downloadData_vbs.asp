<!-- downloadData_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : downloadData_vbs.asp
'*  機能概要    : ダウンロードの準備データを実際にダウンロードする処理のVBScript
'*  備考        : 
'*  更新履歴    : Rev 22.9.5 V2A9-352 新規作成  by 大隈
'************************************************************************

Sub asExecute_DownloadData()
'************************************************************************
'*  関数名      : Function asExecute_DownloadData()
'*  機能概要    : ダウンロードの準備データを実際にダウンロードする処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.9.5 V2A9-352 新規作成  by 大隈
'************************************************************************
    
    Call csWriteDebugLog("asExecute_DownloadData(downloadData_vbs.asp)", "ダウンロード処理")
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName        = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate = apRequestDataMap.GetStr("strWorkCreateDate")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csWriteDebugLog("asExecute_DownloadData(downloadData_vbs.asp)", "apstrWorkCreateDate＝" & apstrWorkCreateDate)
    
    '--------------------------------------------------
    ' ダウンロードレスポンス作成
    '--------------------------------------------------
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateResponse_DownloadData()
        'ダウンロード成功時はここで処理終了
        Response.End()
    Else
        Response.Clear()
        Response.ContentType = "application/octet-stream"
        Response.AddHeader "Content-disposition", "attachment; filename="""""
        Response.Status = "503 Service Unavailable"
        apintResultCode = G_CON_RESULT_CODE_NG
    End If
    
End Sub

    
Sub asCreateResponse_DownloadData()
'************************************************************************
'*  関数名      : Sub asCreateResponse_DownloadData()
'*  機能概要    : メイン処理（ダウンロードレスポンスの作成）
'*  引数        : 無し
'*  備考        : 変数への一時保存なしにダウンロードするサンプル
'*  更新履歴    : Rev 22.9.5 V2A9-352 新規作成  by 大隈
'************************************************************************
    Const CSV_FILENAME = "shokuzaiSetting.csv"
    Dim objBASP
    Dim objCommand
    Dim xSql
    Dim xParameterList
    Dim xArray
    Dim xIdx
    Dim xColCount
    
    Set xParameterList = New ParameterList
    'SQL文
	xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "    WM_食材管理設定2014.企業CD, "
    xSql = xSql & "    M_企業.企業名称, "
    xSql = xSql & "    WM_食材管理設定2014.業態CD, "
    xSql = xSql & "    業態名称, "
    xSql = xSql & "    WM_食材管理設定2014.店舗CD, "
    xSql = xSql & "    店舗名称, "
    xSql = xSql & "    企業食材CD, "
    xSql = xSql & "    企業食材名称, "
    xSql = xSql & "    規格, "
    xSql = xSql & "    発注支援計算方法, "
    xSql = xSql & "    発注定量, "
    xSql = xSql & "    単価単位, "
    xSql = xSql & "    発注入数, "
    xSql = xSql & "    単価, "
    xSql = xSql & "    発注単位, "
    xSql = xSql & "    発注点数量ﾊﾟﾀｰﾝCD, "
    xSql = xSql & "    発注点数量ﾊﾟﾀｰﾝ名称, "
    xSql = xSql & "    発注点, "
    xSql = xSql & "    適正在庫数, "
    xSql = xSql & "    発注定量_単価単位 "
    xSql = xSql & " FROM "
    xSql = xSql & "    WM_食材管理設定2014  WITH(NOLOCK)"
    xSql = xSql & "    INNER JOIN "
    xSql = xSql & "        M_企業 "
    xSql = xSql & "    ON  WM_食材管理設定2014.企業CD = M_企業.企業CD "
    xSql = xSql & "    INNER JOIN "
    xSql = xSql & "        M_業態 "
    xSql = xSql & "    ON  WM_食材管理設定2014.企業CD = M_業態.企業CD "
    xSql = xSql & "    AND WM_食材管理設定2014.業態CD = M_業態.業態CD "
    xSql = xSql & "    INNER JOIN "
    xSql = xSql & "        M_店舗 "
    xSql = xSql & "    ON  WM_食材管理設定2014.企業CD = M_店舗.企業CD "
    xSql = xSql & "　　AND WM_食材管理設定2014.店舗CD = M_店舗.店舗CD "
	
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)

    
On Error Resume Next    'Require for Download ダイレクトダウンロードのため必要
    
    'コマンドオブジェクト取得
    Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, "asCreateResponse_DownloadData(downloadData_vbs.asp)", apstrLogName, agblnDebugMode)
    
    'SQL発行
    Set objRS = objCommand.Execute
    
    If err<>0 Then
        'DBアクセスエラー
        Call csOutputSqlLog_Param(err.number, err.Description, "asCreateResponse_DownloadData(downloadData_vbs.asp)", xSql, xParameterList, "Error", apstrLogName, True)
        Call csWriteErrorLog("asCreateResponse_DownloadData(downloadData_vbs.asp)", "データ取得エラー")
        Response.Clear()
        Response.ContentType = "application/octet-stream"
        Response.AddHeader "Content-disposition", "attachment; filename="""""
        Response.Status = "503 Service Unavailable"
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    
    '--------------------------------------------------------
    ' HTTPレスポンスの生成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=""" & CSV_FILENAME & """"
    Response.Write "企業CD,企業名称,業態CD,業態名称,店舗CD,店舗名称,企業食材CD,企業食材名称,規格,発注支援計算方法,発注定量,単価単位,発注入数,単価,発注単位,発注点数量ﾊﾟﾀｰﾝCD,発注点数量ﾊﾟﾀｰﾝ名称,発注点,適正在庫数,発注定量_単価単位" & vbCrLf
    If objRS.EOF Then
        'データ無し
    Else
        xColCount = objRS.Fields.Count
        Do Until objRS.EOF
            Response.Write afReaLine(xColCount, vbCrLf)
            objRS.MoveNext
        Loop
    End If
    objRS.Close
    Set objCommand = Nothing
    Set xParameterList = Nothing
    
End Sub

Function afReaLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 22.9.5 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim xCol
    Dim xBuf
    xBuf = ""
    For xCol = 0 To vColCount - 1
        If xCol > 0 Then
            xBuf = xBuf & ","
        End If
        xBuf = xBuf & objRS(xCol)
    Next
    afReaLine = xBuf & vstrLineEnd
End Function
%>
