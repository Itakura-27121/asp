<!-- csvDownload_Config.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名	: csvDownload_Config.asp
'*  機能概要	: 自社管理コード設定のCSVダウンロード処理
'*  備考		: 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim aplngMeisaiCount
    Dim aparrMeisai()

Sub asExecute_DownloadData()

	Dim xSql
	Dim xParameterList
    Dim xKigyoCode
    Dim xTenpoCode
    Dim xBumonCode
    DIm xCreateDateTime
    Dim xResultCode

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    xKigyoCode = apRequestDataMap.GetLng("hidKigyoCd_download", 0)
    xTenpoCode = apRequestDataMap.GetLng("hidTenpoCd_download", 0)
    xBumonCode = apRequestDataMap.GetLng("hidBumonCd_download", 0)
    xCreateDateTime = apRequestDataMap.GetStr("hidCreateDateTime_download")

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
    Call csCollectOperationLog("自社管理コード設定CSVダウンロード実施")
    Call csOutputLogDebug("MAIN(csvDownload_Config.asp)", "CSVダウンロード開始", agblnDebugMode)

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	'上位（default_framework）で接続～切断は実行しているため、処理不要

	'--------------------------------------------------
	' CSVデータ取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [自社管理CD] "
    If xCreateDateTime <> "" Then
        xSql = xSql & "FROM [WM_仕入先自社管理コード] WITH (NOLOCK) "
    Else
        xSql = xSql & "FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    End If

    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)

    If xCreateDateTime <> "" Then
        If xKigyoCode > 0 Then
            xSql = xSql & "AND [企業CD] = ? "
            Call xParameterList.AddNumeric(xKigyoCode,8,0)  '企業CD, numeric(8, 0)
        End If
        If xTenpoCode > 0 Then
            xSql = xSql & "AND [店舗CD] = ? "
            Call xParameterList.AddNumeric(xTenpoCode,8,0)  '店舗CD, numeric(8, 0)
        End If
        If xBumonCode > 0 Then
            xSql = xSql & "AND [部門CD] = ? "
            Call xParameterList.AddNumeric(xBumonCode,4,0)  '部門CD, numeric(4, 0)
        End If
        xSql = xSql & "AND [作成日時] = ? "
        xSql = xSql & "AND [SESSIONID] = ? "
        xSql = xSql & "AND [サーバー名] = ? "
        Call xParameterList.AddVarchar(xCreateDateTime, 19)       '作成日時, varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)     'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)       'サーバー名, varchar(20)
        xSql = xSql & "AND [一時保存ﾌﾗｸﾞ] = 0 "
    End If
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngMeisaiCount, aparrMeisai, "csvDownload_Config.asp(SQL)", SESSION("PROCID"), agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Case SQL_DATA_NONE
        Erase aparrMeisai
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
    End Select
    Set xParameterList = Nothing
	
	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
	    '--------------------------------------------------
	    ' DB接続解除
	    '--------------------------------------------------
        '正常時はこれで終わるため、切断実施
	    Call cfCloseDatabase

	    Response.Clear()
	    Response.ContentType = "application/octet-stream"
	    Response.AddHeader "Content-disposition", "attachment; filename=""" & P_CON_CSV_DOWNLOAD_FILENAME & """"

        Call asWriteHeader(vbCrLf)
        Call asWriteData(vbCrLf)
    	Response.End()
    Else
        Response.Clear()
        Response.ContentType = "text/html"
        Response.Charset = "Shift_JIS"
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
End Sub

Sub asWriteHeader(ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : asWriteHeader()
'*  機能概要    : ヘッダ出力
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xIdx
    Dim xstrLine
    xstrLine = ""
    For xIdx = P_CON_IDX_CSVDOWNLOAD_SHIIRESAKICD to P_CON_IDX_CSVDOWNLOAD_JISHAKANRICD  '出力する項目の範囲
        If xIdx > P_CON_IDX_CSVDOWNLOAD_SHIIRESAKICD Then
            xstrLine = xstrLine & ","
        End If
        xstrLine = xstrLine & apCsvHeaderNameList(xIdx)
    Next
    Call Response.Write(xstrLine & vbCrLf)
End Sub

Sub asWriteData(ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : asWriteData()
'*  機能概要    : データ部出力
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xIdx
	For xIdx = 0 To aplngMeisaiCount - 1
    	Response.Write afReadLine(vstrLineEnd, xIdx)
	Next
    
End Sub

Function afReadLine(ByVal vstrLineEnd, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub afReadLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*              : ByVal vIdx        : SQLヒット行
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
	Dim xIdx
	Dim xstrLine
    Dim xstrData
    Dim xlngStatus
	xstrLine = ""
    xlngStatus = 9

	For xIdx = P_CON_IDX_CSVDOWNLOAD_SHIIRESAKICD To P_CON_IDX_CSVDOWNLOAD_JISHAKANRICD   
		If xIdx > P_CON_IDX_CSVDOWNLOAD_SHIIRESAKICD Then
			xstrLine = xstrLine & ","
		End If
        xstrData = aparrMeisai(xIdx, vIdx)

		xstrLine = xstrLine & xstrData
	Next
    Call csOutputLogDebug("afReadLine(csvDownload_Config.asp)", "１行生成：" & xstrLine, agblnDebugMode)
	afReadLine = xstrLine & vstrLineEnd
End Function

%>
