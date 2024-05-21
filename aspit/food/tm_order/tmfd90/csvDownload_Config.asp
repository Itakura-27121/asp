<!-- csvDownload_Config.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名	: csvDownload_Config.asp
'*  機能概要	: 自社管理コード設定のCSVダウンロード処理
'*  備考		: 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

Sub asExecute_DownloadData()

	Dim xintDownloadType
	Dim xSql
	Dim xParameterList
	Dim objCommand
	Dim xColCount
    Dim apResultCnt
    Dim apResultCode

    Dim xKigyoCode
    Dim xTenpoCode
    Dim xBumonCode
    xKigyoCode = apRequestDataMap.GetStr("hidKigyoCd_download")
    xTenpoCode = apRequestDataMap.GetStr("hidTenpoCd_download")
    xBumonCode = apRequestDataMap.GetStr("hidBumonCd_download")
    '     = apRequestDataMap.GetStr("hidCreateDate")
	'agstrLogName		    = apRequestDataMap.GetStr("hidLogName")
	'aplngYoutoCSV           = apRequestDataMap.GetLng("hidYoutoCSV", P_CON_YOUTO_ALL)
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
    Call csCollectOperationLog("自社管理コード設定CSVダウンロード実施")
    Call csOutputLogDebug("MAIN(csvDownload_Config.asp)", "CSVダウンロード開始", agblnDebugMode)

    Call csOutputLogTxt(-1, "【調査用】" & "出力したい内容", "Error", "調査用2024")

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
    xSql = xSql & "FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)
    If Not xKigyoCode = "" Then
        xSql = xSql & " AND [企業CD] = ? "
    End If
        If Not xTenpoCode = "" Then
        xSql = xSql & " AND [店舗CD] = ? "
    End If
        If Not xBumonCode = "" Then
        xSql = xSql & " AND [部門CD] = ? "
    End If
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "

    Set apMeisaiDBResult_JishaKanriCode = cfSelectArrayData(xSql, xParameterList, "MAIN(csvDownload_Config.asp)")
    Select Case apMeisaiDBResult_JishaKanriCode.Code
        Case SQL_SUCCESS
            Call csOutputLogDebug("MAIN(csvDownload_Config.asp)", "SQL発行OK：" & xSql, agblnDebugMode)
        Case Else
            'SQL_NG
            Call csOutputLogDebug("MAIN(csvDownload_Config.asp)", "SQLエラー：エラーコード：" & apMeisaiDBResult_JishaKanriCode.Code, agblnDebugMode)
            If apMeisaiDBResult_JishaKanriCode.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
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
        aplngCSVDownloadResultCode = P_CON_CSV_DOWNLOAD_OK
    	Response.End()
    Else
        Response.Clear()
        Response.ContentType = "text/html"
        Response.Charset = "Shift_JIS"
        aplngCSVDownloadResultCode = P_CON_CSV_DOWNLOAD_ERROR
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
    If apintJishaKanriCodeRecordCount = 0 Then
		'データ無し
	Else
		For xIdx = 0 To apMeisaiDBResult_JishaKanriCode.RecordCnt - 1
    		Response.Write afReadLine(vstrLineEnd, xIdx)
		Next
	End If
    
End Sub

Function afReadLine(ByVal vstrLineEnd, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub afReadLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*              : ByVal vIdx        : SQLヒット行
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 【修正POINT：詳細項目追加】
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
        xstrData = apMeisaiDBResult_JishaKanriCode.RecordTbl(xIdx, vIdx)

		xstrLine = xstrLine & xstrData
	Next
    Call csOutputLogDebug("afReadLine(csvDownload_Config.asp)", "１行生成：" & xstrLine, agblnDebugMode)
	afReadLine = xstrLine & vstrLineEnd
End Function

Function afGetStringByTorikomiUmu(byVal vstrBase, byVal vobjTorikomi, byVal vlngStatus)
'************************************************************************
'*  関数名      : Function afGetStringByTorikomiUmu()
'*  機能概要    : CSVの文字変換、取込設定をもとに詳細ﾌﾗｸﾞ設定
'*  引数        : ByVal vstrBase      : 詳細ﾌﾗｸﾞの値
'*              : ByVal vobjTorikomi  : 取込設定の有無（NULLがあるのでOBJ）
'*              : ByVal vlngStatus    : 対象のｽﾃｰﾀｽ値
'*  戻り値      : 文字列
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************    
    afGetStringByTorikomiUmu = vstrBase

    If IsNull(vobjTorikomi) Then
        'NULL→全店準拠
        afGetStringByTorikomiUmu = aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)
    Else
        If vlngStatus = P_CON_STATUS_FOLLOW_ZENTEN Or vlngStatus = P_CON_STATUS_ZENTEN_RESERVE Then
            'ステータスが全店準拠でも全店準拠
            afGetStringByTorikomiUmu = aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)
        ElseIf cLng(vobjTorikomi) = P_CON_KUBUN_NO_USE Or cLng(vobjTorikomi) = P_CON_KUBUN_NOT_COVERED Then
            afGetStringByTorikomiUmu = ""
        End If
    End If
End Function


Function afGetStringByDetailFlag(ByVal vDetailIdx, byVal vstrData, byVal vobjTorikomi, byVal vlngStatus)
'************************************************************************
'*  関数名      : Function afGetStringByDetailFlag()
'*  機能概要    : 詳細項目の文字列取得
'*  引数        : ByVal vDetailIdx  : 詳細項目の順番
'*              : ByVal vstrData    : 変換前の項目値
'*              : ByVal vobjTorikomi: 上位の取込設定（NULLあり）
'*              : ByVal vlngStatus  : ステータス値（全店設定かを使用）
'*  戻り値      : 出力文字
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xstrData

    afGetStringByDetailFlag = ""
    If vstrData = "9" Then
        xstrData = ""
    Else
    
        xstrData = afGetStringByTorikomiUmu(aparrDetailContents(vDetailIdx)(cLng(vstrData)), vobjTorikomi, vlngStatus)
    End If

    afGetStringByDetailFlag = xstrData

End Function

%>
