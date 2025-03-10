<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr340/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.5.25 備考登録内容によりキー違反になる不具合対応 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*			    : Rev 25.3.7  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353）by メーダーヴィ
'************************************************************************
    Dim agOutputCheckFlg

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")

    apblnEigyoshoResultFlg                = apRequestDataMap.GetBool("blnEigyoshoResultFlg")

    If apstrSourceId = "" Then 
        aplngHikaeOutput            = apRequestDataMap.GetLng("lngHikaeOutput", P_CON_HIKAE_OUTPUT_ON)
    Else
        aplngHikaeOutput            = apRequestDataMap.GetLng("hidlngHikaeOutput", P_CON_HIKAE_OUTPUT_ON)
    End If

    aplngHachuNouhinNoMethod    = apRequestDataMap.GetLng("lngHachuNouhinNoShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    aplngBikouMethod            = apRequestDataMap.GetLng("lngBikouShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
        
    apstrHachuNouhinNoFrom      = apRequestDataMap.GetStr("strHachuNouhinNoFrom")
    apstrHachuNouhinNo          = apRequestDataMap.GetStr("strHachuNouhinNo")
    apstrBikouFrom              = apRequestDataMap.GetStr("strBikouFrom")
    
    If apstrWkComType = CON_SIIRE Then
        aplngNouhinDayShitei        = apRequestDataMap.GetLng("lngNouhinDayShitei", P_CON_DATE_SHITEI_SINGLE)
        apdateNouhinDayDateFrom     = apRequestDataMap.GetStr("dateNouhinDayDateFrom")
        apdateNouhinDayDateTo       = apRequestDataMap.GetStr("dateNouhinDayDateTo")
        apstrSelectEigyoshoCode     = apRequestDataMap.GetStr("idEigyoshoSelector")
        apstrKigyoCode              = apRequestDataMap.GetStr("idKigyoSelector")
        apstrTenpoCode              = apRequestDataMap.GetStr("idTenpoSelector")
    Else
        aplngShiireDayShitei        = apRequestDataMap.GetLng("lngShiireDayShitei", P_CON_DATE_SHITEI_SINGLE)
        apdateShiireDayDateFrom     = apRequestDataMap.GetStr("dateShiireDayDateFrom")
        apdateShiireDayDateTo       = apRequestDataMap.GetStr("dateShiireDayDateTo")
        apstrTenpoCode              = apRequestDataMap.GetLng("lngTenpo", 0)
        apstrShiireCode             = apRequestDataMap.GetLng("lngShiiresaki", 0)
    End If
    
    aplngAllSelectOrCansel      = apRequestDataMap.GetLng("hidAllSelectOrCansel", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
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
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apstrSourceId = "" Then
        If apstrWkComType = CON_SIIRE Then
            '--------------------------------------------------------
            ' 企業略称取得
            '--------------------------------------------------------
            If apstrKigyoCode = "" Or apstrKigyoCode = "0" Then
                apstrKigyoName = "選択無し"
                apstrSelectKigyoCode = 0
            Else
                apstrKigyoName = afSelectKigyoShortName(CLng(apstrKigyoCode))
                apstrSelectKigyoCode = apstrKigyoCode
            End If
            '--------------------------------------------------------
            ' 店舗名称取得
            '--------------------------------------------------------
            If apstrTenpoCode = "" Or apstrTenpoCode = "0" Then
                apstrTenpoName = "選択無し"
                apstrSelectTenpoCode = 0
            Else
                apstrTenpoName = afSelectTenpoShortName(CLng(Left(apstrTenpoCode, 8)), CLng(Right(apstrTenpoCode, 4)))
                apstrSelectKigyoCode = CLng(Left(apstrTenpoCode, 8))
                apstrSelectTenpoCode = CLng(Right(apstrTenpoCode, 4))
            End If
        Else
            '--------------------------------------------------------
            ' 仕入先略称取得
            '--------------------------------------------------------
            If apstrShiireCode = "" Or apstrShiireCode = "0" Then
                apstrShiireName = "選択無し"
                apstrSelectShiireCode = 0
            Else
                apstrShiireName = afSelectShiiresakiShortName(CLng(apstrShiireCode))
                apstrSelectShiireCode = apstrShiireCode
            End If
    
            '--------------------------------------------------------
            ' 店舗名称取得
            '--------------------------------------------------------
            If Not apblnIsTenpo Then
                If apstrTenpoCode = "" Or apstrTenpoCode = "0" Then
                    apstrTenpoName = "選択無し"
                    apstrSelectTenpoCode = 0
                Else
                    apstrSelectTenpoCode = afGetTenpoCd(aplngLogonKigyoCd, apstrTenpoCode)
                    apstrTenpoName = afSelectTenpoShortName(aplngLogonKigyoCd, apstrSelectTenpoCode)
                End If
            Else
                apstrSelectTenpoCode = aplngLogonTenpoCd
                apstrTenpoName = afSelectTenpoShortName(aplngLogonKigyoCd, apstrSelectTenpoCode)
            End If
        End If
        

        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    '全選択ボタンor全選択解除ボタンが押された場合
    ElseIf apstrSourceId = "imgSelectAll_MeisaiSearch" Or apstrSourceId = "imgSelectAllCancel_MeisaiSearch" Then
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_AllSelect() Then
            Exit Sub
        End If

    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WJ_発注書兼納品書一覧 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.5.25 備考登録内容によりキー違反になる不具合対応 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO WJ_発注書兼納品書一覧 "
    xSql = xSql & " (SESSIONID "
    xSql = xSql & " ,作成日時 "
    xSql = xSql & " ,サーバー名 "
    xSql = xSql & " ,企業CD "
    xSql = xSql & " ,仕入先CD "
    xSql = xSql & " ,店舗CD "
    xSql = xSql & " ,納品日 "
    xSql = xSql & " ,発注書兼納品書番号 "
    xSql = xSql & " ,企業略称 "
    xSql = xSql & " ,仕入先略称 "
    xSql = xSql & " ,店舗名称 "
    xSql = xSql & " ,明細行数 "
    xSql = xSql & " ,合計金額 "
    xSql = xSql & " ,備考 "
    xSql = xSql & " ,発注未締ﾌﾗｸﾞ "
    xSql = xSql & " ,出力指定ﾌﾗｸﾞ "
    xSql = xSql & " ,作成元区分 ) "

    xSql = xSql & " SELECT "
    xSql = xSql & "   検索一覧.SESSIONID "
    xSql = xSql & "   , 検索一覧.作成日時 "
    xSql = xSql & "   , 検索一覧.サーバー名 "
    xSql = xSql & "   , 検索一覧.企業CD "
    xSql = xSql & "   , 検索一覧.仕入先CD "
    xSql = xSql & "   , 検索一覧.店舗CD "
    xSql = xSql & "   , 検索一覧.納品日 "
    xSql = xSql & "   , 検索一覧.発注書兼納品書番号 "
    xSql = xSql & "   , M_企業.企業略称 "
    xSql = xSql & "   , M_仕入先.仕入先略称 "
    xSql = xSql & "   , IsNull(M_店舗.店舗名称, '') "
    xSql = xSql & "   , 検索一覧.明細行数 "
    xSql = xSql & "   , IsNull(検索一覧.合計金額, 0) "
    xSql = xSql & "   , 検索一覧.備考 "
    xSql = xSql & "   , 検索一覧.発注未締ﾌﾗｸﾞ "
    xSql = xSql & "   , 検索一覧.出力指定ﾌﾗｸﾞ "
    xSql = xSql & "   , 検索一覧.作成元区分 "
    xSql = xSql & "   FROM ( "

    Call asCreateHacchuNouhinSql(P_CON_GET_MEISAI_SQL, xSql, xParameterList)
        
    xSql = xSql & "    ) 検索一覧 "
    xSql = xSql & "   LEFT JOIN M_企業 "
    xSql = xSql & "     ON 検索一覧.企業CD = M_企業.企業CD "
    xSql = xSql & "   LEFT JOIN M_仕入先 "
    xSql = xSql & "     ON 検索一覧.仕入先CD = M_仕入先.仕入先CD "
    xSql = xSql & "   LEFT JOIN M_店舗 "
    xSql = xSql & "     ON 検索一覧.企業CD = M_店舗.企業CD "
    xSql = xSql & "     AND 検索一覧.店舗CD = M_店舗.店舗CD "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_meisai.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xlngTargetFlg
    Dim xlngKigyoCd
    Dim xlngShiiresakiCd
    Dim xlngTenpoCd
    Dim xstrHacchuDay
    Dim xstrNouhinDay
    Dim xlngHacchuNouhinNo
    Dim xstrBikou
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    xlngTargetFlg           = apRequestDataMap.GetLng("blnTargetFlg_" & vIdx, 0)
    xlngKigyoCd             = apRequestDataMap.GetLng("hidKigyoCd_" & vIdx, 0)
    xlngShiiresakiCd        = apRequestDataMap.GetLng("hidShiiresakiCd_" & vIdx, 0)
    xlngTenpoCd             = apRequestDataMap.GetLng("hidTenpoCd_" & vIdx, 0)
    xstrHacchuDay           = apRequestDataMap.GetStr("hidHacchuDay_" & vIdx)
    xstrNouhinDay           = apRequestDataMap.GetStr("hidNouhinDay_" & vIdx)
    xlngHacchuNouhinNo      = apRequestDataMap.GetCur("hidHacchuNouhinNo_" & vIdx, 0)
    xstrBikou               = apRequestDataMap.GetStr("hidBikou_" & vIdx)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WJ_発注書兼納品書一覧 SET "
    xSql = xSql & "出力指定ﾌﾗｸﾞ = ?"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 企業CD = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    xSql = xSql & " AND 店舗CD = ?"
    xSql = xSql & " AND 納品日 = ?"
    xSql = xSql & " AND 発注書兼納品書番号 = ?"
    xSql = xSql & " AND 備考 = ?"						

    Call xParameterList.AddNumeric(xlngTargetFlg, 1, 0)         '出力指定, numeric(1, 0)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)           '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)      '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xlngTenpoCd, 4, 0)           '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(xstrNouhinDay, 10)           '納品日, varchar(10)
    Call xParameterList.AddNumeric(xlngHacchuNouhinNo, 12, 0)   '発注兼納品No., numeric(12, 0)
    Call xParameterList.AddVarchar(xstrBikou, 100)              '備考, varchar(100)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_AllSelect()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xlngDeleteFlg
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_AllSelect = False
    xlngDeleteFlg           = aplngAllSelectOrCansel
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WJ_発注書兼納品書一覧 SET "
    xSql = xSql & "出力指定ﾌﾗｸﾞ = ?"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddNumeric(xlngDeleteFlg, 1, 0)         '出力指定, numeric(1, 0)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_AllSelect(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_AllSelect = True
    Case Else
        'SQL_NG
        afUpdateWork_AllSelect = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""    
    xSql = xSql & " SELECT "
    xSql = xSql & "   COUNT(*) "
    xSql = xSql & " FROM ( SELECT "
    xSql = xSql & "       'X' AS 件数表示項目 "
    xSql = xSql & "     FROM "
    xSql = xSql & "       WJ_発注書兼納品書一覧 WITH (NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       SESSIONID = ? "
    xSql = xSql & "       AND 作成日時 = ? "
    xSql = xSql & "       AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "     GROUP BY "
    xSql = xSql & "       企業CD "
    xSql = xSql & "       , 店舗CD "
    xSql = xSql & "       , 仕入先CD "
    xSql = xSql & "       , 納品日 "
    xSql = xSql & "       , 発注書兼納品書番号 "
    xSql = xSql & "       , 備考 "
    xSql = xSql & "   ) 件数表示 "
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) > P_CON_MAX_RECORD_COUNT Then
            aplngResultCode = P_CON_RESULT_MAX_RECORD_COUNT_OVER
            Exit Function
        Else
            aplngDataCount = CLng(xDBResult.FirstData)
        End If
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    'SQL(表示ページ以外のチェック状態を取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  Count(*) As 件数 "
    xSql = xSql & "FROM  ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "   ROW_NUMBER() OVER "
    xSql = xSql & "   ( ORDER BY"
    xSql = xSql & " 納品日 "
    xSql = xSql & " , 企業CD "
    xSql = xSql & " , 仕入先CD "
    xSql = xSql & " , 店舗CD "
    xSql = xSql & "           , CASE "
    xSql = xSql & "             WHEN CONVERT(decimal, 発注書兼納品書番号) = 0 "
    xSql = xSql & "             THEN " & P_CON_CONTROL_NUMBER
    xSql = xSql & "             ELSE 発注書兼納品書番号 "
    xSql = xSql & "             END "
    xSql = xSql & "           , CASE WHEN IsNumeric(備考) = 1 AND LEN(備考) <= 12 AND 備考 >= '0' THEN CASE "
    xSql = xSql & "             WHEN CONVERT(decimal, 備考) = 0 "
    xSql = xSql & "             THEN " & P_CON_CONTROL_NUMBER
    xSql = xSql & "             ELSE CONVERT(decimal, 備考) "
    xSql = xSql & "             END "
    xSql = xSql & " 			ELSE " & P_CON_CONTROL_NUMBER
    xSql = xSql & " 			END "

    xSql = xSql & " ) AS 行番号"
    xSql = xSql & "   , 出力指定ﾌﾗｸﾞ "
    xSql = xSql & " FROM WJ_発注書兼納品書一覧 WITH(NOLOCK) "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & "  AND 作成日時 = ?"
    xSql = xSql & "  AND サーバー名 = ?"
    xSql = xSql & "  ) TMP_発注書兼納品書一覧 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  Not 行番号 BETWEEN ? AND ? "
    xSql = xSql & "  AND 出力指定ﾌﾗｸﾞ = 1 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)        '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)          '行番号, numeric(4, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) > 0 Then
            agOutputCheckFlg = 1
        Else
            agOutputCheckFlg = 0
        End If
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    'SQL(表示するページレコードの取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  * "
    xSql = xSql & "FROM  ( "
    xSql = xSql & "SELECT "

    xSql = xSql & "   ROW_NUMBER() OVER "
    xSql = xSql & "   ( ORDER BY"
    xSql = xSql & "   企業CD "
    xSql = xSql & " , 店舗CD "
    xSql = xSql & " , 仕入先CD "
    xSql = xSql & " , 納品日 "
    xSql = xSql & " , CASE "
    xSql = xSql & "   WHEN CONVERT(decimal, 発注書兼納品書番号) = 0 "
    xSql = xSql & "   THEN " & P_CON_CONTROL_NUMBER
    xSql = xSql & "   ELSE 発注書兼納品書番号 "
    xSql = xSql & "   END "
    xSql = xSql & " , CASE WHEN IsNumeric(備考) = 1 AND LEN(備考) <= 12 AND 備考 >= '0' THEN CASE "
    xSql = xSql & "   WHEN CONVERT(decimal, 備考) = 0 "
    xSql = xSql & "   THEN " & P_CON_CONTROL_NUMBER
    xSql = xSql & "   ELSE CONVERT(decimal, 備考) "
    xSql = xSql & "   END "
    xSql = xSql & "   ELSE " & P_CON_CONTROL_NUMBER
    xSql = xSql & "   END "

    xSql = xSql & " ) AS 行番号"

    xSql = xSql & "   , 出力指定ﾌﾗｸﾞ "              '1
    xSql = xSql & "   , 発注未締ﾌﾗｸﾞ "              '2
    xSql = xSql & "   , 発注書兼納品書番号 "        '3
    xSql = xSql & "   , 企業略称 "                  '4
    xSql = xSql & "   , 店舗名称 "                  '5
    xSql = xSql & "   , 仕入先略称 "                '6
    xSql = xSql & "   , SUM(明細行数) AS 明細行数 " '7
    xSql = xSql & "   , SUM(合計金額) AS 合計金額 " '8
    xSql = xSql & "   , 納品日 "                    '9
    xSql = xSql & "   , 備考 "                      '10
    xSql = xSql & "   , 企業CD "                    '11
    xSql = xSql & "   , 仕入先CD "                  '12
    xSql = xSql & "   , 店舗CD "                    '13

    xSql = xSql & " FROM WJ_発注書兼納品書一覧 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"

    xSql = xSql & " 	  GROUP BY "
    xSql = xSql & " 	  出力指定ﾌﾗｸﾞ "
    xSql = xSql & "       , 発注未締ﾌﾗｸﾞ "
    xSql = xSql & "       , 発注書兼納品書番号 "
    xSql = xSql & "       , 企業略称 "
    xSql = xSql & "       , 店舗名称 "
    xSql = xSql & "       , 仕入先略称 "
    xSql = xSql & "       , 納品日 "
    xSql = xSql & "       , 備考 "
    xSql = xSql & "       , 企業CD "
    xSql = xSql & "       , 仕入先CD "
    xSql = xSql & "       , 店舗CD "

    xSql = xSql & "  ) TMP_発注書兼納品書一覧 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  行番号 BETWEEN ? AND ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  行番号 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)        '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)          '行番号, numeric(4, 0)
        
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divKensakuFrame left" style="margin-top : 5px;margin-bottom : 5px; width : 660px;">
        <table>
        <tr>
            <td>       
                <% If apblnIsShiire Then%>
                    納品日
                <% Else %>
                    仕入日 
                <% End If %>
            </td>
            <td>：</td>
            <td>
                <%
                If apblnIsShiire Then
                    Select Case aplngNouhinDayShitei
                    Case P_CON_DATE_SHITEI_SINGLE
                        cwStr(cfFormatDateNengappi(apdateNouhinDayDateFrom) & afGetYoubi(apdateNouhinDayDateFrom))
                    Case P_CON_DATE_SHITEI_MULTIPLE
                        cwStr(cfFormatDateNengappi(apdateNouhinDayDateFrom) & afGetYoubi(apdateNouhinDayDateFrom) & " ～ " & cfFormatDateNengappi(apdateNouhinDayDateTo) & afGetYoubi(apdateNouhinDayDateTo))
                    End Select
                Else
                    Select Case aplngShiireDayShitei
                    Case P_CON_DATE_SHITEI_SINGLE
                        cwStr(cfFormatDateNengappi(apdateShiireDayDateFrom) & afGetYoubi(apdateShiireDayDateFrom))
                    Case P_CON_DATE_SHITEI_MULTIPLE
                        cwStr(cfFormatDateNengappi(apdateShiireDayDateFrom) & afGetYoubi(apdateShiireDayDateFrom) & " ～ " & cfFormatDateNengappi(apdateShiireDayDateTo) & afGetYoubi(apdateShiireDayDateTo))
                    End Select
                End If
                %>
            </td>
        </tr>
        <tr>
            <td width="60px">
                <% If apblnIsShiire Then%>
                    企業名
                <% Else %>
                    仕入先名
                <% End If %>
            </td>
            <td>：</td>
            <td width="300px">
                <% If apblnIsShiire Then
                    cwStr(apstrKigyoName)
                Else
                    cwStr(apstrShiireName)
                End If %>
            </td>
            <td width="50px">
                店舗名
            </td>
            <td>：</td>
            <td width="225px">
                <% cwStr(apstrTenpoName) %>
            </td>
        </tr>
        </table>
    </div>
</div>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons">
<tr>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="143px">
		<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" name="btnPDFSELECT" id="btnPDFSELECT" onclick="asPrePreview(this)" alt="選択データ出力"/>
	</td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()

If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidOutputCheckFlg"     value="<% cwStr(agOutputCheckFlg) %>" />
<input type="hidden" id="hidlngHikaeOutput"     value="<% cwStr(aplngHikaeOutput) %>" />
<input type="hidden" id="hidAllSelectOrCansel"  value="9" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
<br />
<span class="forMessage">※発注書兼納品書No.の「*」は発注締が行われていないデータです。</span>
<tr>
    <td class="cell_header cell_center" width="40px"  nowrap>出力<br />指定</td>
    <td class="cell_header cell_center" width="90px" nowrap>発注書兼<br />納品書No.</td>
    <td class="cell_header cell_center" width="160px" nowrap>
        <% If apblnIsShiire Then%>
            企業名
        <% Else %>
            店舗名
        <% End If %>
    </td>
    <td class="cell_header cell_center" width="160px" nowrap>
        <% If apblnIsShiire Then%>
            店舗名
        <% Else %>
            仕入先名        
        <% End If %>
    </td>
    <td class="cell_header cell_center" width="80px" nowrap>明細行数</td>
    <td class="cell_header cell_center" width="100px" nowrap>合計金額</td>
    <td class="cell_header cell_center" width="70px" nowrap>                
        <% If apblnIsShiire Then%>
            納品日
        <% Else %>
            仕入日 
        <% End If %></td>
    <td class="cell_header cell_center" width="100px" nowrap>備考</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Const IDX_OUTPUT_SHITEI_FLG     = 1
    Const IDX_HACCHU_SHIME_FLG      = 2
    Const IDX_HACCHU_NOUHIN_NO      = 3
    Const IDX_KIGYO_SHORT_NAME      = 4
    Const IDX_TENPO_NAME            = 5
    Const IDX_SHIIRESAKI_SHORT_NAME = 6
    Const IDX_MEISAI_LINE_NUM       = 7
    Const IDX_SUM_MONEY             = 8
    Const IDX_NOUHIN_DAY            = 9
    Const IDX_BIKOU                 = 10
    Const IDX_KIGYO_CODE            = 11
    Const IDX_SHIIRESAKI_CODE       = 12
    Const IDX_TENPO_CODE            = 13
    Const IDX_HACCHU_DAY            = 14
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" name="blnTargetFlg" id="blnTargetFlg_<% cwStr(vIdx) %>" value="1" class="blnTargetFlg" <% cwStr(cfCompareToChecked(CLng(apMeisaiDBResult.RecordTbl(IDX_OUTPUT_SHITEI_FLG, vIdx)), 1)) %>
    </td>
    <td class="cell_field" nowrap>
        <div style="text-align: left;float:left;">
            <% If CLng(apMeisaiDBResult.RecordTbl(IDX_HACCHU_SHIME_FLG, vIdx)) = 0 Then %>
                *
            <% End If %>
        </div>
        <% If apMeisaiDBResult.RecordTbl(IDX_HACCHU_NOUHIN_NO, vIdx) = "0" Then %>
            <div style="text-align: right;float:right;"></div>
        <% Else %>
            <div style="text-align: right;float:right;"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_HACCHU_NOUHIN_NO, vIdx)) %></div>
        <% End If %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% If apblnIsShiire Then%>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_SHORT_NAME, vIdx)) %>
        <% Else %>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx)) %>
        <% End If %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% If apblnIsShiire Then%>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx)) %>
        <% Else %>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHIIRESAKI_SHORT_NAME, vIdx)) %>    
        <% End If %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MEISAI_LINE_NUM, vIdx)) %> 
    </td>
    <td class="cell_field cell_right <% cwStr(afMinusValueCheck(apMeisaiDBResult.RecordTbl(IDX_SUM_MONEY, vIdx))) %>" nowrap>
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SUM_MONEY, vIdx), 0)) %> 
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_NOUHIN_DAY, vIdx)) %> 
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_BIKOU, vIdx)) %> 
        
        <input type="hidden" id="hidKigyoCd_<% cwStr(vIdx) %>"          value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_CODE, vIdx)) %>" />
        <input type="hidden" id="hidShiiresakiCd_<% cwStr(vIdx) %>"     value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHIIRESAKI_CODE, vIdx)) %>" />
        <input type="hidden" id="hidTenpoCd_<% cwStr(vIdx) %>"          value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
        <input type="hidden" id="hidNouhinDay_<% cwStr(vIdx) %>"        value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_NOUHIN_DAY, vIdx)) %>" />
        <input type="hidden" id="hidHacchuNouhinNo_<% cwStr(vIdx) %>"   value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_HACCHU_NOUHIN_NO, vIdx)) %>" />
        <input type="hidden" id="hidBikou_<% cwStr(vIdx) %>"            value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_BIKOU, vIdx)) %>" />
    </td>
    
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
