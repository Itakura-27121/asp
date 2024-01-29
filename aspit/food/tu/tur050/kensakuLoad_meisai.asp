<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tur050/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 小川
'*              : Rev 20.2.12 No.86 「請求書」「買掛承認」の画面仕様変更の件（s-1044） by 田中(瑞)
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
Dim xWorkCreateDate
Dim apStraddleTbl() '[軽減税率開始日]または、[消費税計算方法切替月度]を跨いでいる企業・仕入先
Dim apStraddleCnt
Dim apblnTaxCalcGetsudoChangedShiiresakiExistFlg
Dim apstrKaikakeTaishoDateMax
Dim apstrKaikakeTaishoDateMin
    apStraddleCnt = 0
    apblnTaxCalcGetsudoChangedShiiresakiExistFlg = False
    apstrKaikakeTaishoDateMax = ""
    apstrKaikakeTaishoDateMin = ""
         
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
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngDataCount_On           = apRequestDataMap.GetLng("hidDataCount_On",0)
    aplngKingakuDispFlg         = apRequestDataMap.GetLng("hidKingakuDispFlg",0)

    aplngTaishoDateMethod       = apRequestDataMap.GetLng("lngTaishoDateMethod", P_CON_TAISHO_GETSUDO)

    aplngSelKigyoCd             = apRequestDataMap.GetStr("lngKigyo")
    aplngSelTenpoCd             = apRequestDataMap.GetStr("lngTenpo")
    aplngSelEigyoshoCd          = apRequestDataMap.GetLng("lngEigyosho",0)
    apdateDateFrom              = apRequestDataMap.GetStr("dateDateFrom")
    apdateDateTo                = apRequestDataMap.GetStr("dateDateTo")
    apdateGetsudoDate           = apRequestDataMap.GetStr("dateDetsudoDate_Y") & "/" & apRequestDataMap.GetStr("dateDetsudoDate_M")
    aplngKingakuDisp            = apRequestDataMap.GetLng("lngKingakuDisp", P_CON_KINGAKU_DISP_HONBU)
    aplngTaxRateCalculateKubun  = apRequestDataMap.GetLng("lngTaxRateCalculateKubun", P_CON_TAX_RATE_CALCULATE_KUBUN_ALL)
    apblnIsKaikakezumi          = apRequestDataMap.GetLng("blnIsKaikakezumi",0)
    
    aplngKaiPageTani            = apRequestDataMap.GetLng("lngKaiPage", P_CON_PAGE_TANI_KIGYO)
    aplngGokeiSum               = apRequestDataMap.GetLng("lngGokeiSum", P_CON_GOKEI_SUM_KIGYO)
    aplngMeisaiDetail           = apRequestDataMap.GetLng("lngMeisaiDetail", P_CON_MEISAI_DETAIL_DENPYOSUM)

    apblnIsTenpoShokei          = apRequestDataMap.GetLng("blnIsTenpoShokei",P_CON_CHECK_ON)
    apblnIsBumonShokei          = apRequestDataMap.GetLng("blnIsBumonShokei",P_CON_CHECK_ON)
    apblnIsKamokuShokei         = apRequestDataMap.GetLng("blnIsKamokuShokei",P_CON_CHECK_OFF)
    apblnIsDenpyoShokei         = apRequestDataMap.GetLng("blnIsDenpyoShokei",P_CON_CHECK_ON)

    aplngMenuPhase              = apRequestDataMap.GetLng("hidMenuPhase", P_CON_MENU_URIKAKE)
    apstrSelEigyoshoNm          = apRequestDataMap.GetStr("hidSelEigyoshoNm")
    apstrSelKigyoNm             = apRequestDataMap.GetStr("hidSelKigyoNm")
    apstrSelTenpoNm             = apRequestDataMap.GetStr("hidSelTenpoNm")
    
    aplngIsMessageInvoiceAfter                          = apRequestDataMap.GetLng("blnIsMessageInvoiceAfter", 0)             
    aplngIsMessageReduceStartDateStraddle               = apRequestDataMap.GetLng("blnIsMessageReduceStartDateStraddle", 0)
    aplngIsMessageTaxRateCalculateChangeGetsudoStraddle = apRequestDataMap.GetLng("blnIsMessageTaxRateCalculateChangeGetsudoStraddle", 0)
    aplngIsOldFormat                                    = apRequestDataMap.GetLng("blnIsOldFormat", 0)
       
    xWorkCreateDate             = cfSetDatetime()

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then        
        Call csCollectOperationLog("検索実行")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(xWorkCreateDate)

        'メイン処理呼び出し
        Call asAjaxMain()

        '操作監視履歴作成処理（終了）
        Call cfSrchWriteEndLog_Param(xWorkCreateDate)

        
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 明細表示用のワークテーブル作成処理
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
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
    
    'インボイス非対応消費税計算の期間が存在することを示すフラグを取得
    If Not afGetExistFlgInvoiceNotSupport() Then
        Exit Sub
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

'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 明細表示用のワークテーブル作成処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
Function afInsertWork_MeisaiSearch()
    Dim xDBResult
    
    afInsertWork_MeisaiSearch = False
    
    '--------------------------------------------------------
    ' ワークテーブル内のデータ事前削除
    '--------------------------------------------------------
    If Not afDeleteWork_MeisaiSearch() Then
        Exit Function
    End If
    
    If apblnIsChoai Then
        '--------------------------------------------------------
        ' 対象企業＆受注仕入先を取得
        '--------------------------------------------------------
        Set xDBResult = afGetKigyoAndShiiresakiData()
    Else
        '--------------------------------------------------------
        ' 対象企業を取得
        '--------------------------------------------------------
        Set xDBResult = afGetKigyoData()
    End If
    
    '--------------------------------------------------------
    ' 取得処理がOKならば、結果を全てワークテーブルに登録
    '--------------------------------------------------------
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        If Not afInsertWork_MeisaiSearch_Insert(xDBResult) Then
            Exit Function
        End If
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    '[軽減税率開始日]または[消費税計算方法切替月度]を跨いでいる場合、[出力区分]を「2：非活性」アップデート
    If aplngIsMessageReduceStartDateStraddle = 1 Or _
        aplngIsMessageTaxRateCalculateChangeGetsudoStraddle = 1 Then
        If Not afUpdateWork_OutputKubun() Then
            Exit Function
        End If
    End If
    
    '--------------------------------------------------------
    ' ワークテーブルの行番号を更新
    '--------------------------------------------------------
     If Not afUpdateWork_RowNumber() Then
         Exit Function
     End If
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WU_売掛請求一覧] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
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

Function afGetKigyoAndShiiresakiData()
'************************************************************************
'*  関数名      : Function afGetKigyoAndShiiresakiData
'*  機能概要    : 対象企業＆受注仕入先を取得
'*  引数        : 無し
'*  戻り値      : 実行結果
'*  備考        :
'*  更新履歴    : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xArray
    Dim xIdx
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業仕入先].[企業CD]"
    xSql = xSql & ",[M_企業仕入先].[締日]"
    xSql = xSql & ",[M_企業仕入先].[店舗仕入単価設定区分]"
    xSql = xSql & ",[M_企業].[企業略称]"
    xSql = xSql & ",[M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日]"
    xSql = xSql & ",[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]"
    xSql = xSql & ",[M_企業仕入先].[消費税計算方法切替月度]"
    xSql = xSql & ",[M_企業仕入先].[仕入先CD]"
    xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [M_企業仕入先].[企業CD]"
    xSql = xSql & " INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
    xSql = xSql & " WHERE EXISTS ("
    xSql = xSql & "SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, "", xParameterList, 0) & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業仕入先].[企業CD]"
    If (aplngSelTenpoCd <> "0" AND Left(aplngSelTenpoCd,2) <> "0,") Then
        xArray = Split(aplngSelTenpoCd, ",")
        xSql = xSql & " AND RIGHT('00000000' + CAST(WK_店舗.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(WK_店舗.店舗CD AS VARCHAR), 4)  IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 12)        '企業CD + 店舗CD
        Next
        xSql = xSql & ")"
    End If
    xSql = xSql & ")"
    '画面の選択企業CDの条件
    If (aplngSelKigyoCd <> "0" AND Left(aplngSelKigyoCd,2) <> "0,") Then
        xArray = Split(aplngSelKigyoCd, ",")
        xSql = xSql & " AND [M_企業仕入先].[企業CD] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)    '企業CD
        Next
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_企業仕入先].[企業CD]"
    xSql = xSql & ",[M_企業仕入先].[締日]"
    
    Set afGetKigyoAndShiiresakiData = cfSelectArrayData(xSql, xParameterList, "afGetKigyoAndShiiresakiData(kensakuLoad_meisai.asp)")
    Set xParameterList = Nothing
    
End Function

Function afGetKigyoData()
'************************************************************************
'*  関数名      : Function afGetKigyoData
'*  機能概要    : 対象企業を取得
'*  引数        : 無し
'*  戻り値      : 実行結果
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList

    Dim xIdx
    Dim xArray

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " M_企業仕入先.企業CD, "
    xSql = xSql & " M_企業仕入先.締日, "
    xSql = xSql & " M_企業仕入先.店舗仕入単価設定区分, "

    xSql = xSql & " M_企業.企業略称 "
    xSql = xSql & " , [M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日] "
    xSql = xSql & " , [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] "
    xSql = xSql & " , [M_企業仕入先].[消費税計算方法切替月度] "

    xSql = xSql & "FROM M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "ON   M_ｺﾝﾄﾛｰﾙ.ID = 1 "
    xSql = xSql & "INNER JOIN M_企業 WITH(NOLOCK) "
    xSql = xSql & "ON   M_企業仕入先.企業CD = M_企業.企業CD"
        
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, "", aplngTenpoKbn, "", "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = M_企業仕入先.企業CD"

    If (aplngSelTenpoCd <> "0" AND Left(aplngSelTenpoCd,2) <> "0,") Then
        xArray = Split(aplngSelTenpoCd, ",")
        xSql = xSql & " AND RIGHT('00000000' + CAST(WK_店舗.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(WK_店舗.店舗CD AS VARCHAR), 4)  IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 12)        '企業CD + 店舗CD
        Next
        xSql = xSql & ")"
    End If

	xSql = xSql & ") "

    '画面の選択企業CDの条件
    If (aplngSelKigyoCd <> "0" AND Left(aplngSelKigyoCd,2) <> "0,") Then
        xArray = Split(aplngSelKigyoCd, ",")
        xSql = xSql & " AND M_企業仕入先.企業CD IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)    '企業CD
        Next
        xSql = xSql & ")"
    End If

	xSql = xSql & "AND M_企業仕入先.[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)         '仕入先CD

	xSql = xSql & " ORDER BY "
	xSql = xSql & " [M_企業仕入先].[企業CD] "


    Set afGetKigyoData = cfSelectArrayData(xSql, xParameterList, "afGetKigyoData(kensakuLoad_meisai.asp)")
    Set xParameterList = Nothing

End Function

Function afInsertWork_MeisaiSearch_Insert(ByVal vDBResult_KigyoData)
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Insert
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : vDBResult_KigyoData:企業データ
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.2.12 No.86 「請求書」「買掛承認」の画面仕様変更の件（s-1044） by 田中(瑞)
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Dim xIdx
    Dim xIdx_kigyo
    Dim xArray

    Dim xLoop_KigyoCd
    Dim xLoop_KigyoNm

    Dim xLoop_Simebi
    Dim xLoop_TankaKbn
    Dim xLoop_DateF
    Dim xLoop_DateT
    Dim xLoop_InvoiceStartDate
    Dim xLoop_ReducedTaxRateStartDate
    Dim xLoop_TaxRateCalculateMethodChangeGetsudo
    Dim xLoop_ShiiresakiCode

    Dim xLoop_KaikakeTaishoDate
    Dim xLoop_KaikakeTaishoDate_Min

    Dim xItem_DenpyoKingaku
    Dim xItem_TyouseiTaxKingaku

    Const IDX_KIGYO_CODE                                = 0 '企業CD
    Const IDX_SIMEBI                                    = 1 'M_企業仕入先.締日
    Const IDX_TANKA_KBN                                 = 2 'M_企業仕入先.店舗仕入単価設定区分
    Const IDX_KIGYO_NAME                                = 3 '企業略称
    Const IDX_INVOICE_START_DATE                        = 4 '適格請求書開始日
    Const IDX_REDUCED_TAX_RATE_START_DATE               = 5 '軽減税率開始日
    Const IDX_TAX_RATE_CALCULATE_METHOD_CHANGE_GETSUDO  = 6 '消費税計算方法切替月度
    Const IDX_SHIIRESAKI_CODE                           = 7 '仕入先CD
    
    afInsertWork_MeisaiSearch_Insert = False

    Set xParameterList = New ParameterList

    '企業ループ処理
    For xIdx_kigyo = 0 To (vDBResult_KigyoData.RecordCnt - 1)          

        xLoop_KigyoCd       = vDBResult_KigyoData.RecordTbl(IDX_KIGYO_CODE,xIdx_kigyo)  '企業CD
        xLoop_KigyoNm       = vDBResult_KigyoData.RecordTbl(IDX_KIGYO_NAME,xIdx_kigyo)  '企業略称
        xLoop_Simebi        = vDBResult_KigyoData.RecordTbl(IDX_SIMEBI,xIdx_kigyo)      'M_企業仕入先.締日
        xLoop_TankaKbn      = vDBResult_KigyoData.RecordTbl(IDX_TANKA_KBN,xIdx_kigyo)   'M_企業仕入先.店舗仕入単価設定区分
        xLoop_InvoiceStartDate                      = vDBResult_KigyoData.RecordTbl(IDX_INVOICE_START_DATE,xIdx_kigyo)                          '適格請求書開始日
        xLoop_ReducedTaxRateStartDate               = vDBResult_KigyoData.RecordTbl(IDX_REDUCED_TAX_RATE_START_DATE,xIdx_kigyo)                 '軽減税率開始日
        xLoop_TaxRateCalculateMethodChangeGetsudo   = vDBResult_KigyoData.RecordTbl(IDX_TAX_RATE_CALCULATE_METHOD_CHANGE_GETSUDO,xIdx_kigyo)    '消費税計算方法切替月度
        If apblnIsChoai Then
            xLoop_ShiiresakiCode = vDBResult_KigyoData.RecordTbl(IDX_SHIIRESAKI_CODE,xIdx_kigyo)  '仕入先CD
        Else
            xLoop_ShiiresakiCode = aplngLogonShiiresakiCd  '仕入先CD
        End If

        xLoop_KaikakeTaishoDate_Min = left(cfFormatDateYMD(dateadd("yyyy",-2,cfSetDatetime())),4) + "/01/" + Cstr(xLoop_Simebi) '買掛締判定対象最小日（システム日付の2年前の1月＋M_企業仕入先.締日）

		Select Case aplngTaishoDateMethod
		Case P_CON_TAISHO_GETSUDO	'月度
			    
			'月度指定の場合は、月度から対象期間FROM～TOを求める
			Call csGetGetudoDate(apdateGetsudoDate, xLoop_Simebi, 1, xLoop_DateF, xLoop_DateT)
           
            '買掛締判定日は画面対象月度＋M_企業仕入先.締日
            xLoop_KaikakeTaishoDate = apdateGetsudoDate + "/" + Cstr(xLoop_Simebi)

        Case P_CON_TAISHO_HANI	'日付範囲
			'日付範囲指定の場合は、対象期間FROM～TO
            xLoop_DateF = apdateDateFrom
            xLoop_DateT = apdateDateTo
          
            '買掛締判定日は対象期間TO
            xLoop_KaikakeTaishoDate = apdateDateTo

		End Select

        If apstrKaikakeTaishoDateMin = "" Or apstrKaikakeTaishoDateMin > xLoop_DateF Then
            apstrKaikakeTaishoDateMin = xLoop_DateF
        End If

        If apstrKaikakeTaishoDateMax = "" Or apstrKaikakeTaishoDateMax < xLoop_DateT Then
            apstrKaikakeTaishoDateMax = xLoop_DateT
        End If
           
        '金額表示区分
        Dim xKingakuExcludeTaxColumnName    '税抜金額項目名
        Dim xTaxColumnName                  '消費税項目名
        If (aplngKingakuDisp = P_CON_KINGAKU_DISP_HONBU) Then
            xItem_DenpyoKingaku             = "伝票金額_内税込"
            xKingakuExcludeTaxColumnName    = "伝票金額_税抜"
            xTaxColumnName                  = "伝票金額_消費税"
        Else
            xItem_DenpyoKingaku             = "店舗伝票金額_内税込"
            xKingakuExcludeTaxColumnName    = "店舗伝票金額_税抜"
            xTaxColumnName                  = "店舗伝票金額_消費税"
        End If
        
        xParameterList.Clear()
        'SQL文
        xSql = ""
        xSql = xSql & "INSERT INTO [WU_売掛請求一覧] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業略称]"
        xSql = xSql & ",[買掛締]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[売掛金額]"
        xSql = xSql & ",[買掛金額]"
        xSql = xSql & ",[差異金額]"
        xSql = xSql & ",[未検品金額]"
        xSql = xSql & ",[未出荷金額]"
        xSql = xSql & ",[売掛税抜金額]"
        xSql = xSql & ",[買掛税抜金額]"
        xSql = xSql & ",[差異税抜金額]"
        xSql = xSql & ",[売掛消費税]"
        xSql = xSql & ",[買掛消費税]"
        xSql = xSql & ",[差異消費税]"
        xSql = xSql & ",[調整消費税金額]"
        xSql = xSql & ",[出力区分]"
        xSql = xSql & ",[受注仕入先CD]"
        xSql = xSql & ",[受注仕入先名]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ? AS [SESSIONID]"
        xSql = xSql & ", ? AS [作成日時]"
        xSql = xSql & ", ? AS [サーバー名]"

        Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)                 'サーバー名, varchar(20)

        xSql = xSql & ",M_企業仕入先.企業CD "
        xSql = xSql & ", ? "
        Call xParameterList.AddVarchar(xLoop_KigyoNm, 30)                   '企業略称, varchar(20)

        xSql = xSql & ",CASE WHEN ? <= 買掛締年月日 THEN "
        '①
        xSql = xSql & "     '済' "
        Call xParameterList.AddVarchar(xLoop_KaikakeTaishoDate, 19)         '買掛締判定日

        xSql = xSql & "ELSE "
        xSql = xSql & "     CASE WHEN M_企業仕入先.買掛締承認区分 = 0 THEN "
        xSql = xSql & "         CASE WHEN ? <= 買掛締年月日 THEN "
        '②
        xSql = xSql & "             買掛締年月日 "
        Call xParameterList.AddVarchar(xLoop_KaikakeTaishoDate_Min, 19)     '買掛締判定最小日

        xSql = xSql & "         ELSE "
        '③
        xSql = xSql & "		   '' "                                           
        xSql = xSql & "         END "
        xSql = xSql & "     ELSE "
        xSql = xSql & "         CASE WHEN 買掛締年月日_仮締 < ? THEN "
        Call xParameterList.AddVarchar(xLoop_KaikakeTaishoDate, 19)         '買掛締判定日
        xSql = xSql & "             CASE WHEN ? <= 買掛締年月日 THEN "
        Call xParameterList.AddVarchar(xLoop_KaikakeTaishoDate_Min, 19)     '買掛締判定最小日
        '④
        xSql = xSql & "                 買掛締年月日 "
        xSql = xSql & "             ELSE "
        '⑤
        xSql = xSql & "                 '' "
        xSql = xSql & "             END "
        xSql = xSql & "         ELSE "
        xSql = xSql & "             CASE M_企業仕入先.買掛締承認区分 "
        xSql = xSql & "             WHEN 2 THEN "
        '⑥
        xSql = xSql & "                 '仮締済' "
        xSql = xSql & "             WHEN 1 THEN "
        xSql = xSql & "                 CASE 仮締承認ﾌﾗｸﾞ "
        xSql = xSql & "                 WHEN 0 THEN "
        '⑦
        xSql = xSql & "                     '仮締未承認' "
        xSql = xSql & "                 WHEN 1 THEN "
        '⑧
        xSql = xSql & "                     '仮締承認済' "
        xSql = xSql & "                 END "
        xSql = xSql & "             END "
        xSql = xSql & "         END "
        xSql = xSql & "     END "
        xSql = xSql & " END "

        xSql = xSql & ",M_企業仕入先.消費税計算区分 "

        'M_企業仕入先.店舗仕入単価設定区分=1(業者閲覧不可)かつ金額表示区分=店舗金額の場合は、金額を空白表示
        If ((Clng(xLoop_TankaKbn) = 1) And (aplngKingakuDisp = P_CON_KINGAKU_DISP_TENPO)) Then
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "

            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
            xSql = xSql & ",Null "
        Else
            xSql = xSql & ",ISNULL(売掛金額,0) "
            xSql = xSql & ",ISNULL(買掛金額,0) "
            xSql = xSql & ",IsNull(売掛金額,0)-IsNull(買掛金額,0) "
            xSql = xSql & ",ISNULL(未検品金額,0) "
            xSql = xSql & ",ISNULL(未出荷金額,0) "
    
            xSql = xSql & ", ISNULL([売掛税抜金額], 0)"
            xSql = xSql & ", ISNULL([買掛税抜金額], 0)"
            xSql = xSql & ", ISNULL([売掛税抜金額], 0) - ISNULL([買掛税抜金額], 0) AS [差異税抜金額]"
            xSql = xSql & ", ISNULL([売掛消費税], 0)"
            xSql = xSql & ", ISNULL([買掛消費税], 0)"
            xSql = xSql & ", ISNULL([売掛消費税], 0) - ISNULL([買掛消費税], 0) AS [差異消費税]"
            xSql = xSql & ", ISNULL([調整消費税金額],0) "           
        End If
    
        xSql = xSql & ",CASE WHEN ? <= 買掛締年月日 THEN "
        Call xParameterList.AddVarchar(xLoop_KaikakeTaishoDate, 19)         '買掛締判定日

        xSql = xSql & "     CASE M_企業仕入先.消費税計算区分 "
        xSql = xSql & "     WHEN 0 THEN "
        If (aplngGokeiSum <> P_CON_GOKEI_SUM_KIGYO) Then
            xSql = xSql & "     9 "
        Else
            xSql = xSql & "     1 "
        End If
        xSql = xSql & "     WHEN 2 THEN "
        If (aplngGokeiSum = P_CON_GOKEI_SUM_BUMON) Then
            xSql = xSql & "     9 "
        Else
            xSql = xSql & "     1 "
        End If
        xSql = xSql & "     ELSE 1 END "
            
        xSql = xSql & " ELSE 1 "

        xSql = xSql & " END "
        xSql = xSql & ",[M_企業仕入先].[仕入先CD] AS [受注仕入先CD]"
        xSql = xSql & ",[M_企業仕入先].[仕入先略称] AS [受注仕入先名]"

        '*---------------------*
        '   M_企業仕入先
        '*---------------------*
        xSql = xSql & "FROM M_企業仕入先 WITH(NOLOCK) "

        '*---------------------*
        '   S_買掛締F
        '*---------------------*
        xSql = xSql & "     LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "             TOP 1 企業CD,仕入先CD, "
        xSql = xSql & "             買掛締年月日 "
        xSql = xSql & "         FROM S_買掛締F WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ? "
        xSql = xSql & "         AND 仕入先CD = ? "
        xSql = xSql & "         ORDER BY 買掛締年月日 DESC "
        xSql = xSql & "     ) S_買掛締F  "
        xSql = xSql & "     ON   M_企業仕入先.企業CD = S_買掛締F.企業CD "
        xSql = xSql & "     AND  M_企業仕入先.仕入先CD = S_買掛締F.仕入先CD "
        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD, numeric(8, 0)

        '*---------------------*
        '   S_買掛仮締F
        '*---------------------*
        xSql = xSql & "     LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "             TOP 1 企業CD, 仕入先CD,"
        xSql = xSql & "             買掛締年月日 AS 買掛締年月日_仮締,"
        xSql = xSql & "             仮締承認ﾌﾗｸﾞ"
        xSql = xSql & "         FROM S_買掛仮締F WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ? "
        xSql = xSql & "         AND 仕入先CD = ? "
        xSql = xSql & "         ORDER BY 買掛締年月日 DESC "
        xSql = xSql & "    ) S_買掛仮締F  "
        xSql = xSql & "    ON   M_企業仕入先.企業CD = S_買掛仮締F.企業CD "
        xSql = xSql & "    AND  M_企業仕入先.仕入先CD = S_買掛仮締F.仕入先CD "
        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD, numeric(8, 0)

        '*---------------------*
        '   S_入出荷予定伝票HF
        '*---------------------*
        xSql = xSql & "    LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "             企業CD,仕入先CD "
        xSql = xSql & "         FROM S_入出荷予定伝票HF WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ? "
        xSql = xSql & "         AND 仕入先CD = ? "
        xSql = xSql & "         AND 精算仕入日 BETWEEN ? AND ? "
        xSql = xSql & "         AND 支払区分 = 0 "
        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD
        Call xParameterList.AddVarchar(xLoop_DateF, 19)                 '対象日FROM
        Call xParameterList.AddVarchar(xLoop_DateT, 19)                 '対象日TO
        
        If (aplngSelEigyoshoCd <> "0") Then
            If (aplngSelEigyoshoCd = "-1") Then
            '営業所設定なし
                xSql = xSql & "         AND 仕入先営業所CD = 0 "
            Else
            '選択営業所
                xSql = xSql & "         AND 仕入先営業所CD = ? "
                Call xParameterList.AddNumeric(aplngSelEigyoshoCd, 8,0)         '営業所CD
            End If
        End If


        If (aplngSelTenpoCd <> "0" AND Left(aplngSelTenpoCd,2) <> "0,") Then
            xArray = Split(aplngSelTenpoCd, ",")
            xSql = xSql & " AND RIGHT('00000000' + CAST(企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(店舗CD AS VARCHAR), 4)  IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 12)        '企業CD + 店舗CD
            Next
            xSql = xSql & ")"
        Else
            '全ての店舗
            If apblnIsChoai Then
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, "", xParameterList, 0) & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
                xSql = xSql & "   AND WK_店舗.[店舗CD] = [S_入出荷予定伝票HF].[店舗CD]"
                xSql = xSql & ")"
            End If
        End If
        If apblnIsChoai Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '帳合仕入先CD
        Else
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] > 0"
            xSql = xSql & ")"
        End If

        xSql = xSql & "         GROUP BY 企業CD,仕入先CD "
        xSql = xSql & "    ) S_入出荷予定伝票HF  "
        xSql = xSql & "    ON   M_企業仕入先.企業CD = S_入出荷予定伝票HF.企業CD "
        xSql = xSql & "    AND  M_企業仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD "


        '*------------------------------*
        '   S_入出荷予定伝票HF(未検品)
        '*------------------------------*
        xSql = xSql & "    LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "             企業CD,仕入先CD, "
        xSql = xSql & "             SUM(" & xItem_DenpyoKingaku & ") AS 未検品金額 "
        xSql = xSql & "         FROM VS_入出荷予定伝票HF WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ? "
        xSql = xSql & "         AND 仕入先CD = ? "
        xSql = xSql & "         AND 精算仕入日 BETWEEN ? AND ? "
        xSql = xSql & "         AND 支払区分 = 0 "
        xSql = xSql & "         AND 検品ﾌﾗｸﾞ = 0 "
        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD, numeric(8, 0)
        Call xParameterList.AddVarchar(xLoop_DateF, 19)                 '対象日FROM
        Call xParameterList.AddVarchar(xLoop_DateT, 19)                 '対象日TO

        If (aplngSelEigyoshoCd <> "0") Then
            If (aplngSelEigyoshoCd = "-1") Then
            '営業所設定なし
                xSql = xSql & "         AND 仕入先営業所CD = 0 "
            Else
            '選択営業所
                xSql = xSql & "         AND 仕入先営業所CD = ? "
                Call xParameterList.AddNumeric(aplngSelEigyoshoCd, 8,0)         '営業所CD
            End If
        End If

        If (aplngSelTenpoCd <> "0" AND Left(aplngSelTenpoCd,2) <> "0,") Then
            xArray = Split(aplngSelTenpoCd, ",")
            xSql = xSql & " AND RIGHT('00000000' + CAST(企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(店舗CD AS VARCHAR), 4)  IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 12)        '企業CD + 店舗CD
            Next
            xSql = xSql & ")"
        Else
            '全ての店舗
            If apblnIsChoai Then
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, "", xParameterList, 0) & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.[企業CD] = [VS_入出荷予定伝票HF].[企業CD]"
                xSql = xSql & "   AND WK_店舗.[店舗CD] = [VS_入出荷予定伝票HF].[店舗CD]"
                xSql = xSql & ")"
            End If
        End If
        If apblnIsChoai Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_入出荷予定伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_入出荷予定伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '帳合仕入先CD
        Else
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_入出荷予定伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_入出荷予定伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] > 0"
            xSql = xSql & ")"
        End If
        xSql = xSql & "         GROUP BY 企業CD,仕入先CD "
        xSql = xSql & "    ) S_入出荷予定伝票HF_未検品  "
        xSql = xSql & "    ON   M_企業仕入先.企業CD = S_入出荷予定伝票HF_未検品.企業CD "
        xSql = xSql & "    AND  M_企業仕入先.仕入先CD = S_入出荷予定伝票HF_未検品.仕入先CD "


        '*------------------------------*
        '   S_入出荷予定伝票HF(未出荷)
        '*------------------------------*
        xSql = xSql & "    LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "             企業CD,仕入先CD, "
        xSql = xSql & "             SUM(" & xItem_DenpyoKingaku & ") AS 未出荷金額 "
        xSql = xSql & "         FROM VS_入出荷予定伝票HF WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ? "
        xSql = xSql & "         AND 仕入先CD = ? "
        xSql = xSql & "         AND 精算仕入日 BETWEEN ? AND ? "
        xSql = xSql & "         AND 支払区分 = 0 "
        xSql = xSql & "         AND 出荷確定ﾌﾗｸﾞ = 0 "
        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD
        Call xParameterList.AddVarchar(xLoop_DateF, 19)                 '対象日FROM
        Call xParameterList.AddVarchar(xLoop_DateT, 19)                 '対象日TO

        If (aplngSelEigyoshoCd <> "0") Then
            If (aplngSelEigyoshoCd = "-1") Then
            '営業所設定なし
                xSql = xSql & "         AND 仕入先営業所CD = 0 "
            Else
            '選択営業所
                xSql = xSql & "         AND 仕入先営業所CD = ? "
                Call xParameterList.AddNumeric(aplngSelEigyoshoCd, 8,0)         '営業所CD
            End If
        End If

        If (aplngSelTenpoCd <> "0" AND Left(aplngSelTenpoCd,2) <> "0,") Then
            xArray = Split(aplngSelTenpoCd, ",")
            xSql = xSql & " AND RIGHT('00000000' + CAST(企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(店舗CD AS VARCHAR), 4)  IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 12)        '企業CD + 店舗CD
            Next
            xSql = xSql & ")"
        Else
            '全ての店舗
            If apblnIsChoai Then
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, "", xParameterList, 0) & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.[企業CD] = [VS_入出荷予定伝票HF].[企業CD]"
                xSql = xSql & "   AND WK_店舗.[店舗CD] = [VS_入出荷予定伝票HF].[店舗CD]"
                xSql = xSql & ")"
            End If
        End If
        If apblnIsChoai Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_入出荷予定伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_入出荷予定伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '帳合仕入先CD
        Else
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_入出荷予定伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_入出荷予定伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] > 0"
            xSql = xSql & ")"
        End If

        xSql = xSql & "         GROUP BY 企業CD,仕入先CD "
        xSql = xSql & "    ) S_入出荷予定伝票HF_未出荷  "
        xSql = xSql & "    ON   M_企業仕入先.企業CD = S_入出荷予定伝票HF_未出荷.企業CD "
        xSql = xSql & "    AND  M_企業仕入先.仕入先CD = S_入出荷予定伝票HF_未出荷.仕入先CD "

        '*---------------------*
        '   S_売上伝票HF
        '*---------------------*
        xSql = xSql & "    LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "             企業CD,仕入先CD, "
        xSql = xSql & "             SUM(" & xItem_DenpyoKingaku & ") AS 売掛金額 "
        xSql = xSql & "             , SUM(ISNULL(" & xKingakuExcludeTaxColumnName & ", 0)) AS 売掛税抜金額 "
        xSql = xSql & "             , SUM(ISNULL(" & xTaxColumnName & ", 0)) AS 売掛消費税 "
        xSql = xSql & "         FROM VS_売上伝票HF WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ? "
        xSql = xSql & "         AND 仕入先CD = ? "
        xSql = xSql & "         AND 売上日 BETWEEN ? AND ? "
        xSql = xSql & "         AND 支払区分 = 0 "
        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD
        Call xParameterList.AddVarchar(xLoop_DateF, 19)                 '対象日FROM
        Call xParameterList.AddVarchar(xLoop_DateT, 19)                 '対象日TO

        If (aplngSelEigyoshoCd <> "0") Then
            If (aplngSelEigyoshoCd = "-1") Then
            '営業所設定なし
                xSql = xSql & "         AND 仕入先営業所CD = 0 "
            Else
            '選択営業所
                xSql = xSql & "         AND 仕入先営業所CD = ? "
                Call xParameterList.AddNumeric(aplngSelEigyoshoCd, 8,0)         '営業所CD
            End If
        End If

        If (aplngSelTenpoCd <> "0" AND Left(aplngSelTenpoCd,2) <> "0,") Then
            xArray = Split(aplngSelTenpoCd, ",")
            xSql = xSql & " AND RIGHT('00000000' + CAST(企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(店舗CD AS VARCHAR), 4)  IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 12)        '企業CD + 店舗CD
            Next
            xSql = xSql & ")"
        Else
            '全ての店舗
            If apblnIsChoai Then
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, "", xParameterList, 0) & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.[企業CD] = [VS_売上伝票HF].[企業CD]"
                xSql = xSql & "   AND WK_店舗.[店舗CD] = [VS_売上伝票HF].[店舗CD]"
                xSql = xSql & ")"
            End If
        End If
        If apblnIsChoai Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_売上伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_売上伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '帳合仕入先CD
        Else
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_売上伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_売上伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] > 0"
            xSql = xSql & ")"
        End If

        xSql = xSql & "         GROUP BY 企業CD,仕入先CD "
        xSql = xSql & "    ) S_売上伝票HF  "
        xSql = xSql & "    ON   M_企業仕入先.企業CD = S_売上伝票HF.企業CD "
        xSql = xSql & "    AND  M_企業仕入先.仕入先CD = S_売上伝票HF.仕入先CD "

        '*---------------------*
        '   S_仕入伝票HF
        '*---------------------*
        xSql = xSql & "    LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "             企業CD,仕入先CD, "
        xSql = xSql & "             SUM(CASE WHEN 伝票区分 <> 2 THEN ("& xItem_DenpyoKingaku &") ELSE 0 END ) AS 買掛金額 "
        xSql = xSql & "             ,SUM(ISNULL(" & xKingakuExcludeTaxColumnName & ", 0)) AS 買掛税抜金額 "
        xSql = xSql & "             ,SUM(CASE WHEN 伝票区分 <> 2 THEN ISNULL(" & xTaxColumnName & ", 0) ELSE 0 END ) AS 買掛消費税 "
        xSql = xSql & "             ,SUM(CASE WHEN 伝票区分 = 2 THEN ISNULL(" & xTaxColumnName & ", 0) ELSE 0 END ) AS 調整消費税金額 "
        xSql = xSql & "         FROM VS_仕入伝票HF WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ? "
        xSql = xSql & "         AND 仕入先CD = ? "
        xSql = xSql & "         AND 精算仕入日 BETWEEN ? AND ? "
        xSql = xSql & "         AND 支払区分 = 0 "
        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD
        Call xParameterList.AddVarchar(xLoop_DateF, 19)                 '対象日FROM
        Call xParameterList.AddVarchar(xLoop_DateT, 19)                 '対象日TO
       
        If (aplngSelEigyoshoCd <> "0") Then
            If (aplngSelEigyoshoCd = "-1") Then
            '営業所設定なし
                xSql = xSql & "         AND 仕入先営業所CD = 0 "
            Else
            '選択営業所
                xSql = xSql & "         AND 仕入先営業所CD = ? "
                Call xParameterList.AddNumeric(aplngSelEigyoshoCd, 8,0)         '営業所CD
            End If
        End If
        
        If (aplngSelTenpoCd <> "0" AND Left(aplngSelTenpoCd,2) <> "0,") Then
            xArray = Split(aplngSelTenpoCd, ",")
            xSql = xSql & " AND RIGHT('00000000' + CAST(企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(店舗CD AS VARCHAR), 4)  IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 12)        '企業CD + 店舗CD
            Next
            xSql = xSql & ")"
        Else
            '全ての店舗
            If apblnIsChoai Then
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, "", xParameterList, 0) & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.[企業CD] = [VS_仕入伝票HF].[企業CD]"
                xSql = xSql & "   AND WK_店舗.[店舗CD] = [VS_仕入伝票HF].[店舗CD]"
                xSql = xSql & ")"
            End If
        End If
        If apblnIsChoai Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_仕入伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_仕入伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] = ?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '帳合仕入先CD
        Else
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [S_ﾄｰﾎｰ発注伝票付加情報HF] WITH(NOLOCK)"
            xSql = xSql & " WHERE [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD] = [VS_仕入伝票HF].[企業CD]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号] = [VS_仕入伝票HF].[企業伝票番号]"
            xSql = xSql & "   AND [S_ﾄｰﾎｰ発注伝票付加情報HF].[帳合仕入先CD] > 0"
            xSql = xSql & ")"
        End If

        xSql = xSql & "         GROUP BY 企業CD,仕入先CD"
        xSql = xSql & "    ) S_仕入伝票HF  "
        xSql = xSql & "    ON   M_企業仕入先.企業CD = S_仕入伝票HF.企業CD "
        xSql = xSql & "    AND  M_企業仕入先.仕入先CD = S_仕入伝票HF.仕入先CD "

        xSql = xSql & "WHERE "
        xSql = xSql & "    M_企業仕入先.企業CD = ? "
        xSql = xSql & "AND M_企業仕入先.仕入先CD = ? "

        xSql = xSql & "AND (S_入出荷予定伝票HF.企業CD IS NOT NULL OR S_仕入伝票HF.企業CD IS NOT NULL)" 

        '検索条件：消費税計算区分
        Select Case aplngTaxRateCalculateKubun
            Case P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO
                xSql = xSql & "AND M_企業仕入先.消費税計算区分 = 0 "
            Case P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO
                xSql = xSql & "AND M_企業仕入先.消費税計算区分 = 2 "
            Case P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON
                xSql = xSql & "AND M_企業仕入先.消費税計算区分 = 3 "
            Case P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO
                xSql = xSql & "AND M_企業仕入先.消費税計算区分 = 1 "
        End Select

        Call xParameterList.AddNumeric(xLoop_KigyoCd, 8, 0)             '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(xLoop_ShiiresakiCode, 8, 0)      '仕入先CD, numeric(8, 0)



        '月度指定で、買掛締済み企業のみ出力の場合は条件追加
        If (aplngTaishoDateMethod = P_CON_TAISHO_GETSUDO) And (apblnIsKaikakezumi = P_CON_CHECK_ON) Then
            xSql = xSql & "AND 買掛締年月日 >= ? "
            Call xParameterList.AddVarchar(xLoop_DateT, 19)             '対象日TO
        End If

        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Insert(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS

            '--------------------------------------------------------
            ' 登録したデータを元に各メッセージを表示するかチェック
            '--------------------------------------------------------
            Call asCheckDisplayFlag(xLoop_KigyoCd, xLoop_ShiiresakiCode, xLoop_DateF, xLoop_DateT, xLoop_Simebi, xLoop_InvoiceStartDate, xLoop_ReducedTaxRateStartDate, xLoop_TaxRateCalculateMethodChangeGetsudo)

        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select           
    Next
    
    afInsertWork_MeisaiSearch_Insert = True
    
End Function

Sub asCheckDisplayFlag(ByVal vKigyoCode, ByVal vShiiresakiCode, ByVal vDateF, ByVal vDateT, ByVal vShimeDay, ByVal vInvoiceStartDate, ByVal vReducedTaxRateStartDate, ByVal vTaxRateCalculateMethodChangeGetsudo)
'************************************************************************
'*  関数名      : Function asCheckDisplayFlag
'*  機能概要    : 登録データから表示非表示項目をどうするかチェック
'*  引数        : vKigyoCode                            ：企業CD
'*              : vShiiresakiCode                       ：仕入先CD
'*              : vDateF                                ：検索年月日From
'*              : vDateT                                ：検索年月日To
'*              : vShimeDay                             ：締日
'*              : vInvoiceStartDate                     ：軽減税率開始日
'*              : vReducedTaxRateStartDate              ：適格請求書開始日
'*              : vTaxRateCalculateMethodChangeGetsudo  ：消費税計算方法切替月度
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************

    Dim xTempIsMessageReduceStartDateStraddle
    Dim xTempIsMessageTaxRateCalculateChangeGetsudoStraddle
    xTempIsMessageReduceStartDateStraddle = 0
    xTempIsMessageTaxRateCalculateChangeGetsudoStraddle = 0

    '適格請求書開始日以降のデータがある場合、メッセージ表示
    If vInvoiceStartDate <= vDateT Then
        aplngIsMessageInvoiceAfter = 1
    End If
        
    '[軽減税率開始日]を跨いでいる場合、メッセージ表示
    Dim xGetsudo_ReducedTaxStartDate
    Dim xGetsudo_DateFrom
    Dim xGetsudo_DateTo
    Call csGetGetudo(vReducedTaxRateStartDate,vShimeDay,1,xGetsudo_ReducedTaxStartDate)
    Call csGetGetudo(vDateF,vShimeDay,1,xGetsudo_DateFrom)
    Call csGetGetudo(vDateT,vShimeDay,1,xGetsudo_DateTo)
    If aplngTaishoDateMethod = P_CON_TAISHO_HANI Then
        If xGetsudo_DateFrom < xGetsudo_ReducedTaxStartDate And _
            xGetsudo_ReducedTaxStartDate <= xGetsudo_DateTo Then
            
            xTempIsMessageReduceStartDateStraddle = 1
            aplngIsMessageReduceStartDateStraddle = 1
        End If
    End If

    '[軽減税率開始日]より前のデータがある場合、旧フォーマット
    If xGetsudo_DateFrom < xGetsudo_ReducedTaxStartDate Then
        aplngIsOldFormat = 1
    End If
            
    '[消費税計算方法切替月度]を跨ぐデータがある場合、メッセージ表示
    If xGetsudo_DateFrom < vTaxRateCalculateMethodChangeGetsudo And _
        vTaxRateCalculateMethodChangeGetsudo <= xGetsudo_DateTo Then
            
        xTempIsMessageTaxRateCalculateChangeGetsudoStraddle = 1
        aplngIsMessageTaxRateCalculateChangeGetsudoStraddle = 1
    End If

    '[軽減税率開始日]または[消費税計算方法切替月度]を跨いでいる企業は、[出力区分]更新用に格納
    If xTempIsMessageReduceStartDateStraddle = 1 Or xTempIsMessageTaxRateCalculateChangeGetsudoStraddle = 1 Then
        If apStraddleCnt = 0 Then
            ReDim apStraddleTbl(1, apStraddleCnt)
        Else
            Redim Preserve apStraddleTbl(1, apStraddleCnt)
        End If
        apStraddleTbl(0, apStraddleCnt) = vKigyoCode
        apStraddleTbl(1, apStraddleCnt) = vShiiresakiCode
        apStraddleCnt = apStraddleCnt + 1
    End If

End Sub

Function afUpdateWork_OutputKubun()
'************************************************************************
'*  関数名      : Function afUpdateWork_OutputKubun
'*  機能概要    : [出力区分]を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_OutputKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WU_売掛請求一覧] SET"
    xSql = xSql & "[出力区分] = 2"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [出力区分] <> 9" '出力不可優先
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(29)
    
    xSql = xSql & " AND ("
    Dim xIdx
    For xIdx = 0 To apStraddleCnt - 1
        If xIdx > 0 Then
            xSql = xSql & " OR "
        End If
        xSql = xSql & "([企業CD] = ? AND [受注仕入先CD] = ?)"
        Call xParameterList.AddNumeric(apStraddleTbl(0, xIdx), 8, 0)    '企業CD
        Call xParameterList.AddNumeric(apStraddleTbl(1, xIdx), 8, 0)    '受注仕入先CD
    Next
    xSql = xSql & ")"


    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_OutputKubun(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_OutputKubun = True
    Case Else
        'SQL_NG
        afUpdateWork_OutputKubun = False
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xlngKigyoCd
    Dim xlngShiiresakiCd
    Dim xlngOutputFlg

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngKigyoCd     = apRequestDataMap.GetLng("lngKigyoCd_" & vIdx, 0)
    xlngShiiresakiCd = apRequestDataMap.GetLng("lngJuchuShiiresakiCd_" & vIdx, 0)
    xlngOutputFlg   = apRequestDataMap.GetLng("blnOutputFlg_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WU_売掛請求一覧] SET"
    xSql = xSql & "[出力区分] = ?"
    Call xParameterList.AddNumeric(xlngOutputFlg, 1, 0)         '削除フラグ, numeric(1, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(29)
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)           '企業CD, numeric(8, 0)
    If apblnIsChoai Then
        xSql = xSql & " AND [受注仕入先CD] = ?"
        Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)  '受注仕入先CD, numeric(8, 0)
    End If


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



Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WU_売掛請求一覧] SET"
    xSql = xSql & " [行番号] = 0"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber①(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WU_売掛請求一覧] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WU_売掛請求一覧].[SESSIONID]"
    xSql = xSql & ",[WU_売掛請求一覧].[作成日時]"
    xSql = xSql & ",[WU_売掛請求一覧].[サーバー名]"

    xSql = xSql & ",[WU_売掛請求一覧].[企業CD]"
    xSql = xSql & ",[WU_売掛請求一覧].[受注仕入先CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " [WU_売掛請求一覧].[企業CD]"
    xSql = xSql & ",[WU_売掛請求一覧].[受注仕入先CD]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WU_売掛請求一覧]"
    xSql = xSql & " WHERE [WU_売掛請求一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WU_売掛請求一覧].[作成日時] = ?"
    xSql = xSql & " AND [WU_売掛請求一覧].[サーバー名] = ?"

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)

    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WU_売掛請求一覧].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WU_売掛請求一覧].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WU_売掛請求一覧].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WU_売掛請求一覧].[企業CD]"
    xSql = xSql & " AND TMP.[受注仕入先CD] = [WU_売掛請求一覧].[受注仕入先CD]"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber②(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumber = True
    Case Else
        afUpdateWork_RowNumber = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetExistFlgInvoiceNotSupport()
'************************************************************************
'*  関数名      : Function afGetExistFlgInvoiceNotSupport
'*  機能概要    : インボイス非対応消費税計算期間存在フラグを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 藤本
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xParameterList
    Dim xDBResult
    Dim xSql

    afGetExistFlgInvoiceNotSupport = False

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     CASE WHEN MAX(計算列_新消費税計算方法開始日) >  ? "
    Call xParameterList.AddVarchar(apstrKaikakeTaishoDateMin, 19)   '最小対象日FROM
    xSql = xSql & "           AND dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7), MIN(M_企業仕入先.締日), 1) <= ? "
    Call xParameterList.AddVarchar(apstrKaikakeTaishoDateMax, 19)   '最大対象日TO
    xSql = xSql & "          THEN 1 ELSE 0 END AS インボイス非対応消費税計算期間存在フラグ "
    xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "    ON ID = 1"
    xSql = xSql & " WHERE EXISTS ( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM  WU_売掛請求一覧 WITH(NOLOCK) "
    xSql = xSql & "     WHERE [SESSIONID] = ?"
    xSql = xSql & "       AND [作成日時] = ?"
    xSql = xSql & "       AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    xSql = xSql & "       AND WU_売掛請求一覧.企業CD = M_企業仕入先.企業CD "
    xSql = xSql & "       AND WU_売掛請求一覧.受注仕入先CD = M_企業仕入先.仕入先CD "
    xSql = xSql & "   ) "
    xSql = xSql & " GROUP BY "
    xSql = xSql & " M_ｺﾝﾄﾛｰﾙ.軽減税率開始日"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetExistFlgInvoiceNotSupport(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.FirstData = "1" Then
            apblnTaxCalcGetsudoChangedShiiresakiExistFlg = True
        End If
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    afGetExistFlgInvoiceNotSupport = True

End Function 

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 20.2.12 No.86 「請求書」「買掛承認」の画面仕様変更の件（s-1044） by 田中(瑞)
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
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
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WU_売掛請求一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList①(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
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
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"           '0
    xSql = xSql & ",[企業略称]"         '1
    xSql = xSql & ",[買掛締]"           '2
    xSql = xSql & ",[消費税計算区分]"   '3
    xSql = xSql & ",[売掛金額]"         '4
    xSql = xSql & ",[買掛金額]"         '5
    xSql = xSql & ",[差異金額]"         '6
    xSql = xSql & ",[未検品金額]"       '7
    xSql = xSql & ",[未出荷金額]"       '8
    xSql = xSql & ",[出力区分]"         '9
    xSql = xSql & ",[売掛税抜金額]"     '10
    xSql = xSql & ",[買掛税抜金額]"     '11
    xSql = xSql & ",[差異税抜金額]"     '12
    xSql = xSql & ",[売掛消費税]"       '13
    xSql = xSql & ",[買掛消費税]"       '14
    xSql = xSql & ",[差異消費税]"       '15
    xSql = xSql & ",[調整消費税金額]"   '16
    xSql = xSql & ",[受注仕入先CD]"     '17
    xSql = xSql & ",[受注仕入先名]"     '18
    xSql = xSql & " FROM [WU_売掛請求一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"

    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList②(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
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
    xParameterList.Clear()
    
    'SQL文(表示分以外の明細で出力区分=1（選択あり）のデータ件数を取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WU_売掛請求一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE NOT EXISTS ("
    xSql = xSql & "     SELECT [企業CD]"
    xSql = xSql & "     FROM [WU_売掛請求一覧] AS [WU_売掛請求一覧_表示分] WITH(NOLOCK) "
    xSql = xSql & "     WHERE [SESSIONID] = ?"
    xSql = xSql & "     AND [作成日時] = ?"
    xSql = xSql & "     AND [サーバー名] = ?"    
    xSql = xSql & "     AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & "     AND [WU_売掛請求一覧_表示分].[企業CD] = [WU_売掛請求一覧].企業CD"
    xSql = xSql & "     AND [WU_売掛請求一覧_表示分].[受注仕入先CD] = [WU_売掛請求一覧].受注仕入先CD"
    xSql = xSql & "     )"

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)

    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [出力区分] = 1"

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList③(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount_On = CLng(xDBResult.FirstData)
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

    Set xParameterList = Nothing


    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xDateF
    Dim xDateT
    Dim xName

    If apstrSourceId = "" Then

        '検索ボタン押下時

        Select Case aplngTaishoDateMethod
        Case P_CON_TAISHO_GETSUDO
            xDateF = cfFormatDateNengappi(CDate(apdateGetsudoDate & "/01"))
        Case Else
            xDateF = cfFormatDateNengappi(CDate(apdateDateFrom))
            xDateT = cfFormatDateNengappi(CDate(apdateDateTo))
        End Select

%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 5px;">
        <table>
        <tr>
            <td style="min-width: 95px">
                対象日
            </td>
            <td>：</td>
            <td style="min-width: 230px">

                <%
                 Select Case aplngTaishoDateMethod
                 Case P_CON_TAISHO_GETSUDO
                     xDateF = cfFormatDateNengappi(CDate(apdateGetsudoDate & "/01"))
                     cwStr(left(xDateF,8) & "度")

                 Case Else

                    xDateF = cfFormatDateNengappi(CDate(apdateDateFrom))
                    xDateT = cfFormatDateNengappi(CDate(apdateDateTo))
                    cwStr(xDateF & " ～ " & xDateT)
                 End Select
                
                %>
            </td>
            <% If Not apblnIsChoai Then %>
            <td style="min-width: 80px">
                営業所名
            </td>
            <td>：</td>
            <td style="min-width: 150px">
                <% cwStr(apstrSelEigyoshoNm) %>
            </td>
            <% End If %>
        </tr>
        <tr>
            <td>企業名</td>
            <td>：</td>
            <td><% 

                xName = apstrSelKigyoNm
                If (Left(aplngSelKigyoCd,2) <> "0,") AND (UBound(Split(aplngSelKigyoCd,",")) > 0) Then
                    xName = xName & "　他" & UBound(Split(aplngSelKigyoCd,",")) & "企業"
                End If
                cwStr(xName) 
                
                %></td>
            <td>店舗名</td>
            <td>：</td>
            <td><% 
                
                xName = apstrSelTenpoNm
                If (Left(aplngSelTenpoCd,2) <> "0,") AND (UBound(Split(aplngSelTenpoCd,",")) > 0) Then
                    xName = xName & "　他" & UBound(Split(aplngSelTenpoCd,",")) & "店舗"
                End If
                cwStr(xName)                 

                %></td>
        </tr>
        <tr>
            <td>消費税計算区分</td>
            <td>：</td>
            <td>
                <%
                    Select Case aplngTaxRateCalculateKubun
                    
                    Case P_CON_TAX_RATE_CALCULATE_KUBUN_ALL
                        cwStr("全て")
                    Case P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO
                        cwStr("企業請求単位")
                    Case P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO
                        cwStr("店舗請求単位")
                    Case P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON
                        cwStr("部門請求単位")
                    Case Else
                        cwStr("伝票単位")
                    End Select               
                %>
            </td>
            <%If (aplngKingakuDispFlg = P_CON_KINGAKU_DISP) Then%>
                <td>金額表示区分</td>
                <td>：</td>
                <td>
                    <%
                      Select Case aplngKingakuDisp
                     Case P_CON_KINGAKU_DISP_HONBU
                         cwStr("本部金額")

                     Case Else
                        cwStr("店舗金額")
                     End Select               
                    %>
                </td>
            <%End If%>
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) レイアウト崩れの対応 by 小川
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
        <td colspan="10">
            <span class="forMessage">※買掛締前、かつ消費税計算単位が「伝票単位」以外で合計金額の出力単位と消費税計算区分が異なる場合、</span>
        </td>
    </tr>
    <tr>
        <td colspan="10">
            <span class="forMessage">　 実際の消費税と異なる場合がございますのでご注意ください。</span>
        </td>
    </tr>
    <%If aplngIsMessageInvoiceAfter = 1 Then %>    
        <tr>
            <td colspan="10">
                <span class="forMessage"><br />※消費税計算単位が「伝票単位」以外の場合、合計金額欄と消費税計算単位が一致する場合のみ
            </td>
        </tr>
        <tr>
            <td colspan="10">
                <span class="forMessage">　 インボイス対応が可能となりますのでご注意ください。</span>
            </td>
        </tr>
    <%End If %>
    <%If aplngIsMessageReduceStartDateStraddle = 1 Then %>
        <tr>
            <td colspan="10">
                <span class="forMessage"><br />※軽減税率開始日（2019年10月1日）を含む月度以降と、それよりも前の月度を同一帳票内に含むよう出力することはできません。</span>
            </td>
        </tr>
    <%End If %>
    <%If aplngIsMessageTaxRateCalculateChangeGetsudoStraddle = 1 Then %>
        <tr>
            <td colspan="10">
                <span class="forMessage"><br />※消費税計算方法が異なる月度を同一帳票内に含むよう出力することはできません。</span>
            </td>
        </tr>
    <%End If %>    
    <%' 新フォーマットかつインボイス非対応消費税計算の期間を抽出するかつ伝票明細表示の場合に以下メッセージ表示 '%>
    <%If aplngIsOldFormat = 0 AND apblnTaxCalcGetsudoChangedShiiresakiExistFlg AND aplngMeisaiDetail = P_CON_MEISAI_DETAIL_DENPYO Then %>
        <tr>
            <td colspan="10">
                <span class="forMessage"><br />※企業仕入先マスタの消費税計算方法区分と異なる消費税区分の商品の場合、明細の金額は非表示となります。</span>
            </td>
        </tr>
    <%End If %>    
    <tr>
        <td colspan="10">
            <br />
        </td>
    </tr>


<tr>

    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
         onclick="asClickAllSelectButton();" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
         onclick="$('#divResult_MeisaiSearch input.blnOutputFlg').prop('checked', false);" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SELECTDATA_PDF) %>" id="imgOutPDF" name="imgOutPDF" class="img_button" alt="選択データ出力" title="選択データ出力" />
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
    <td width="70px" class="cell_left">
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
        If (xIdx + 1 > P_CON_MEISAI_HEADER) Then
            If ((xIdx + 1) mod P_CON_MEISAI_HEADER = 1) Then
                Call asCreateHtml_MeisaiSearch_TableHeader()
            End If
        End If

        Call asCreateHtml_MeisaiSearch_TableField(xIdx)

    Next
End If
%>
</table>

<table id="tblPageButtons2">
<tr>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
         onclick="asClickAllSelectButton();" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
         onclick="$('#divResult_MeisaiSearch input.blnOutputFlg').prop('checked', false);" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SELECTDATA_PDF) %>" id="imgOutPDF" name="imgOutPDF" class="img_button" alt="選択データ出力" title="選択データ出力" />
    </td>
</tr>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidDataCount_On"       value="<% cwStr(aplngDataCount_On) %>" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.2.12 No.86 「請求書」「買掛承認」の画面仕様変更の件（s-1044） by 田中(瑞)
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="40px" nowrap>出力</td>
    <td class="cell_header cell_center" width="100px" nowrap>企業名</td>
    <td class="cell_header cell_center" width="80px" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_Kaikakejime')">
            買掛締
        </span>
    </td>
    <% If apblnIsChoai Then %>
        <td class="cell_header cell_center" width="160px" nowrap>受注仕入先名</td>
    <% End If %>
    <td class="cell_header cell_center" width="140px" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_ShohizeiKbn')">
            消費税計算区分
        </span>
    </td>
    <% If aplngIsOldFormat = 1 Then %>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_Urikake')">
                売掛金額
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_Kaikake')">
                買掛金額
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_TyouseiShouhizei')">
                調整消費税金額
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_Sai')">
                差異金額
            </span>
        </td>
    <% Else %>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_UrikakeExcludeTax')">
                売掛税抜金額
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_UrikakeTax')">
                売掛消費税
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_KaikakeExcludeTax')">
                買掛税抜金額
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_KaikakeTax')">
                買掛消費税
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_TyouseiShouhizei')">
                調整消費税金額
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_SaiExcludeTax')">
                差異税抜金額
            </span>
        </td>
        <td class="cell_header cell_center" width="*" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_SaiTax')">
                差異消費税
            </span>
        </td>
    <% End If %>
    <td class="cell_header cell_center" width="*" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_Mikenpin')">
            未検品金額
        </span>
    </td>
    <td class="cell_header cell_center" width="*" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_Mishukka')">
            未出荷金額
        </span>
    </td>
    <td class="cell_header cell_center" width="*" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TUR050_KingakuSettei')">
            金額計算設定内容
        </span>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.2.12 No.86 「請求書」「買掛承認」の画面仕様変更の件（s-1044） by 田中(瑞)
'************************************************************************
    Const IDX_KIGYO_CODE            = 0
    Const IDX_KIGYO_NAME            = 1
    Const IDX_KAIKAKEJIME           = 2
    Const IDX_SHOHIZEI_KBN          = 3
    Const IDX_URIKAKE_KINGAKU       = 4
    Const IDX_KAIKAKE_KINGAKU       = 5
    Const IDX_SAI_KINGAKU           = 6
    Const IDX_MIKENPIN_KINGAKU      = 7
    Const IDX_MISHUKKA_KINGAKU      = 8
    Const IDX_OUTPUT_KBN            = 9
    Const IDX_URIKAKE_EXCLUDE_TAX   = 10'売掛税抜金額
    Const IDX_KAIKAKE_EXCLUDE_TAX   = 11'買掛税抜金額
    Const IDX_SAI_EXCLUDE_TAX       = 12'差異税抜金額
    Const IDX_URIKAKE_TAX           = 13'売掛消費税
    Const IDX_KAIKAKE_TAX           = 14'買掛消費税
    Const IDX_SAI_TAX               = 15'差異消費税
    Const IDX_TYOUSEI_TAX           = 16'調整消費税金額
    Const IDX_JUCHU_SHIIRESAKI_CD   = 17'受注仕入先CD
    Const IDX_JUCHU_SHIIRESAKI_NAME = 18'受注仕入先名
    Dim xKubunNm
    Dim xKaikakejime
    Dim xDivName


    Select Case Clng(apMeisaiDBResult.RecordTbl(IDX_SHOHIZEI_KBN, vIdx))
    Case P_CON_ZEI_KBN_KIGYO
        xKubunNm = "企業単位"
    Case P_CON_ZEI_KBN_DENPYO
        xKubunNm = "伝票単位"
    Case P_CON_ZEI_KBN_TENPO
        xKubunNm = "店舗単位"
    Case P_CON_ZEI_KBN_BUMON
        xKubunNm = "部門単位"
    End Select

    If (right(apMeisaiDBResult.RecordTbl(IDX_KAIKAKEJIME, vIdx),2) = "99") Then
        xKaikakejime = cfFormatDateYMD(DateAdd("d", -1, DateAdd("m", 1, Left(apMeisaiDBResult.RecordTbl(IDX_KAIKAKEJIME, vIdx), 7) & "/01")))
    Else
        xKaikakejime = apMeisaiDBResult.RecordTbl(IDX_KAIKAKEJIME, vIdx)
    End if

    If (aplngMenuPhase = P_CON_MENU_URIKAKE) Then
        xDivName = "divUrikakeDescription"
    Else
        xDivName = "divSeikyuDescription"
    End If

%>
<tr>
    <!--出力-->
    <td class="cell_field cell_center" nowrap>
        <%If (Clng(apMeisaiDBResult.RecordTbl(IDX_OUTPUT_KBN, vIdx)) = 9) Then%>
            <img src="<% cwStr(G_CON_IMG_BTN_CHK_DISABLED) %>" valign="middle" class="point" onclick="asShowLayer('<% cwStr(xDivName) %>');" 
                value="1"  name="chkKenpin">
                <input type="hidden" id="blnOutputFlg_<% cwStr(vIdx) %>" value="9" />

        <%ElseIf Clng(apMeisaiDBResult.RecordTbl(IDX_OUTPUT_KBN, vIdx)) = 2 Then %>
            <input type="checkbox" id="blnOutputFlg_<% cwStr(vIdx) %>" value="1" class="blnOutputFlg" disabled />
        <%Else %>
            <input type="checkbox" id="blnOutputFlg_<% cwStr(vIdx) %>" value="1" class="blnOutputFlg" 
             <% cwStr(cfCompareToChecked(CLng(apMeisaiDBResult.RecordTbl(IDX_OUTPUT_KBN, vIdx)), 1)) %> />
        <%End If%>
    </td>
    <!--企業名-->
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_NAME, vIdx)) %>
        <input type="hidden" id="lngKigyoCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_CODE, vIdx)) %>" />
        <input type="hidden" id="lngKigyoNm_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_NAME, vIdx)) %>" />
    </td>
    <!--買掛締-->
    <td class="cell_field cell_center" nowrap>
        <% cwStr(xKaikakejime) %>
    </td>
    <% If apblnIsChoai Then %>
        <!--受注仕入先名-->
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_JUCHU_SHIIRESAKI_NAME, vIdx)) %>
            <input type="hidden" id="lngJuchuShiiresakiCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_JUCHU_SHIIRESAKI_CD, vIdx)) %>" />
        </td>
    <% End If %>
    <!--消費税計算区分-->
    <td class="cell_field cell_center" nowrap>
        <% cwStr(xKubunNm) %>    
    </td>
    <% If aplngIsOldFormat = 1 Then %>
        <!--売掛金額-->
        <td class="cell_field cell_right" nowrap>
          <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_URIKAKE_KINGAKU, vIdx), 0))%>
        </td>
        <!--買掛金額-->
        <td class="cell_field cell_right" nowrap>
            <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_KAIKAKE_KINGAKU, vIdx), 0))%>
        </td>
        <!--調整消費税金額-->
        <td class="cell_field cell_right" nowrap>
            <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_TYOUSEI_TAX, vIdx), 0))%>
        </td>
        
        <!--差異金額-->
        <td class="cell_field cell_right" nowrap>
            <%If Not IsNull(apMeisaiDBResult.RecordTbl(IDX_SAI_KINGAKU, vIdx)) Then%>
                <%If (Clng(apMeisaiDBResult.RecordTbl(IDX_SAI_KINGAKU, vIdx)) >= 0) Then%>
                    <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SAI_KINGAKU, vIdx), 0))%>
                <%Else%>
                    <span style="color:red;"><% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SAI_KINGAKU, vIdx), 0))%></span>
                <%End If%>
            <%End If%>
        </td>
    <% Else %>
        <!--売掛税抜金額-->
        <td class="cell_field cell_right" nowrap>
            <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_URIKAKE_EXCLUDE_TAX, vIdx), 0))%>

        </td>
        <!--売掛消費税-->
        <td class="cell_field cell_right" nowrap>
            <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_URIKAKE_TAX, vIdx), 0))%>

        </td>
        <!--買掛税抜金額-->
        <td class="cell_field cell_right" nowrap>
            <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_KAIKAKE_EXCLUDE_TAX, vIdx), 0))%>

        </td>
        <!--買掛消費税-->
        <td class="cell_field cell_right" nowrap>
            <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_KAIKAKE_TAX, vIdx), 0))%>

        </td>
        <!--調整消費税金額-->
        <td class="cell_field cell_right" nowrap>
            <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_TYOUSEI_TAX, vIdx), 0))%>
        </td>
        <!--差異税抜金額-->
        <td class="cell_field cell_right" nowrap>
            <%If Not IsNull(apMeisaiDBResult.RecordTbl(IDX_SAI_EXCLUDE_TAX, vIdx)) Then%>
                <%If (Clng(apMeisaiDBResult.RecordTbl(IDX_SAI_EXCLUDE_TAX, vIdx)) >= 0) Then%>
                    <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SAI_EXCLUDE_TAX, vIdx), 0))%>
                <%Else%>
                    <span style="color:red;"><% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SAI_EXCLUDE_TAX, vIdx), 0))%></span>
                <%End If%>
            <%End If%>
        </td>
        <!--差異消費税-->
        <td class="cell_field cell_right" nowrap>
            <%If Not IsNull(apMeisaiDBResult.RecordTbl(IDX_SAI_TAX, vIdx)) Then%>
                <%If (Clng(apMeisaiDBResult.RecordTbl(IDX_SAI_TAX, vIdx)) >= 0) Then%>
                    <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SAI_TAX, vIdx), 0))%>
                <%Else%>
                    <span style="color:red;"><% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_SAI_TAX, vIdx), 0))%></span>
                <%End If%>
            <%End If%>
        </td>
    <% End If %>
    <!--未検品金額-->
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_MIKENPIN_KINGAKU, vIdx), 0))%>
    </td>
    <!--未出荷金額-->
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(IDX_MISHUKKA_KINGAKU, vIdx), 0))%>
    </td>
    <!--金額計算設定内容-->
    <td class="cell_field cell_center" nowrap>
        <img src="<% cwStr(G_CON_IMG_BTN_CHECK) %>" name="imgKaikakejime_<% cwStr(vIdx) %>" class="img_button"
            alt="確認" title="確認" onclick="asOpenPopupSetteiLayer(<% cwStr(vIdx)%>);"/>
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
