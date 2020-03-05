<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf040/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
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
    Set apRequestDataMap = New RequestDataMap
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrKensakuType        = apRequestDataMap.GetStr("strKensakuType")
    apdateNouhinDate        = apRequestDataMap.GetStr("dateNouhinDate")
    aplngKamoku             = apRequestDataMap.GetLng("lngKamoku", 0)
    apstrShiiresakiHaisou   = apRequestDataMap.GetStr("strShiiresakiHaisou")
    aplngShiiresaki         = apRequestDataMap.GetLng("lngShiiresaki", 0)
    aplngHaisou             = apRequestDataMap.GetLng("lngHaisou", 0)
    aplngHaisouPattern      = apRequestDataMap.GetStr("lngHaisouPattern")
    apstrKigyoShokuzai      = apRequestDataMap.GetStr("strKigyoShokuzai")
    aplngDisplayCount       = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngSortOrder          = apRequestDataMap.GetLng("lngSortOrder", P_CON_SORT_ORDER_TENPO_CD)
    apstrGyotai             = apRequestDataMap.GetStr("strGyotai")
    apstrChiku              = apRequestDataMap.GetStr("strChiku")
    apstrTenpo              = apRequestDataMap.GetStr("strTenpo")
    apstrBumonCdFrom        = apRequestDataMap.GetStr("strBumonCdFrom")
    apstrBumonCdTo          = apRequestDataMap.GetStr("strBumonCdTo")
    apstrBumonCd            = Replace(apRequestDataMap.GetStr("strBumonCd"), vbLf, ",")
    aplngBumonCdShiteiMethod= apRequestDataMap.GetLng("lngBumonCdShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrBumonName          = apRequestDataMap.GetStr("strBumonName")
    apblnOnlyNoBumon        = apRequestDataMap.GetBool("blnOnlyNoBumon")
    apblnWithoutNoOrderbook = apRequestDataMap.GetBool("blnWithoutNoOrderbook")
    apstrKitenDay           = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrWorkCreateDate     = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngPageHoukou         = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber          = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId           = apRequestDataMap.GetStr("strSourceId")
    apstrReqHatchuSoteibi = apstrKitenDay
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Select Case apstrKensakuType
        Case "imgCmdSearch"
            Call csCollectOperationLog("検索実行")
        Case "imgCmdOrderEnteredSearch"
            Call csCollectOperationLog("発注入力済検索")
        End Select
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apdateNouhinDate＝【" & apdateNouhinDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrShiiresakiHaisou＝【" & apstrShiiresakiHaisou & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrKigyoShokuzai＝【" & apstrKigyoShokuzai & "】")
        Select Case aplngBumonCdShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            apstrBumonCdTo = ""
            apstrBumonCd = ""
        Case G_CON_SHITEI_METHOD_RANGE
            apstrBumonCd = ""
        Case G_CON_SHITEI_METHOD_MULTIPLE
            apstrBumonCdFrom = ""
            apstrBumonCdTo = ""
        End Select
    Else
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "ページ遷移")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrSourceId＝【" & apstrSourceId & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngDisplayCount＝【" & aplngDisplayCount & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngRcdNumber＝【" & aplngRcdNumber & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（開始）
            Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        End If
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        If apstrSourceId = "" And aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
            '操作監視履歴作成処理（終了）
            Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        End If
        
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    
    If apstrSourceId = "" Then '検索実行 or 発注入力済検索
        'アクションログ出力(検索開始)
        Select Case apstrKensakuType
        Case "imgCmdSearch"
            Call csPutUserActionLog(P_CON_PROCID, "□検索処理開始")
        Case "imgCmdOrderEnteredSearch"
            Call csPutUserActionLog(P_CON_PROCID, "□発注入力済検索処理開始")
        End Select
        Call csPutUserActionLog(P_CON_PROCID, "  [仕入先CD]      ：" & aplngShiiresaki)
        Call csPutUserActionLog(P_CON_PROCID, "  [納品日]        ：" & apdateNouhinDate)
        Call csPutUserActionLog(P_CON_PROCID, "  [指定科目CD]    ：" & aplngKamoku)
        Call csPutUserActionLog(P_CON_PROCID, "  [企業食材CD]    ：" & apstrKigyoShokuzai)
        Call csPutUserActionLog(P_CON_PROCID, "  [表示件数]      ：" & aplngDisplayCount)
        Call csPutUserActionLog(P_CON_PROCID, "  [表示順CD]      ：" & aplngSortOrder)
        Call csPutUserActionLog(P_CON_PROCID, "  [業態CD]        ：" & apstrGyotai)
        Call csPutUserActionLog(P_CON_PROCID, "  [地区CD]        ：" & apstrChiku)
        Call csPutUserActionLog(P_CON_PROCID, "  [店舗IDX]       ：" & apstrTenpo)
        Select Case CLng(aplngBumonCdShiteiMethod)
        Case G_CON_SHITEI_METHOD_VALUE
            Call csPutUserActionLog(P_CON_PROCID, "  [検索区分]      ：値指定")
        Case G_CON_SHITEI_METHOD_MULTIPLE
            Call csPutUserActionLog(P_CON_PROCID, "  [検索区分]      ：複数指定")
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            Call csPutUserActionLog(P_CON_PROCID, "  [検索区分]      ：前方一致")
        Case G_CON_SHITEI_METHOD_RANGE
            Call csPutUserActionLog(P_CON_PROCID, "  [検索区分]      ：範囲指定")
        End Select
        Call csPutUserActionLog(P_CON_PROCID, "  [部門CD_From]   ：" & apstrBumonCdFrom)
        Call csPutUserActionLog(P_CON_PROCID, "  [部門CD_To]     ：" & apstrBumonCdTo)
        Call csPutUserActionLog(P_CON_PROCID, "  [部門CD_Multi]  ：" & apstrBumonCd)
        Call csPutUserActionLog(P_CON_PROCID, "  [部門名称]      ：" & apstrBumonName)
        Call csPutUserActionLog(P_CON_PROCID, "  [部門設定無し]  ：" & apblnOnlyNoBumon)
        Call csPutUserActionLog(P_CON_PROCID, "  [オーダーブック]：" & apblnWithoutNoOrderbook)
        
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
    
    If apstrSourceId = "" Then
        'アクションログ出力(検索終了)
        Call csPutUserActionLog(P_CON_PROCID, "  [検索処理結果]  ：検索処理終了 (" & apMeisaiDBResult.RecordCnt & "件)")
    End If
    
End Sub

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注入力更新2014] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    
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


'***********************************************************************************************************************
'*-----  ワークテーブル作成ロジック群-ココカラ
'***********************************************************************************************************************

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : ワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xlngNouhinDateWeek          '納品日曜日区分
    Dim xlngNouhinDateWeekNumber    '納品日第？○曜日
    Dim xblnNouhinDateIsHoliday     '納品日が祝祭日か否か
    Dim xHaisouPatternDBResult      '配送パターンCDリストのDBResult
    Dim xlngHaisouPatternCd         '配送パターンCD
    Dim xObjVbsOrder
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    '○発注想定日の取得
    Set xObjVbsOrder = New vbs_order_cpt
    Call xObjVbsOrder.SetRequiredItem(P_CON_PROCID, agblnDebugMode)
    apstrReqHatchuSoteibi = xObjVbsOrder.cfGetHatchuSoteibi()
    Set xObjVbsOrder = Nothing
    
    '○納品日についての情報取得
    xlngNouhinDateWeek = WeekDay(apdateNouhinDate, 1)
    xlngNouhinDateWeekNumber = cfGetMonthWeekNumber(apdateNouhinDate)
    If Not afIsHoliday(apdateNouhinDate, xblnNouhinDateIsHoliday) Then
        Exit Function
    End If
    
    '○処理対象店舗ワーク[WH_本部発注入力_対象店舗2014]の作成（処理対象店舗部門の存在チェック）
    If Not afInsertTenpoWork() Then
        Exit Function
    End If
    
    '○配送パターンCDリストの取得
    If Not afGetListOfHaisouPattern(xHaisouPatternDBResult) Then
        Exit Function
    End If
    
    '○配送パターン単位処理
    For xIdx = 0 To xHaisouPatternDBResult.RecordCnt - 1
        xlngHaisouPatternCd = CLng(xHaisouPatternDBResult.RecordTbl(0, xIdx))
        
        '○中間ワーク[WH_本部発注入力_中間2014]の事前削除
        If Not afDeleteInterWork() Then
            Exit Function
        End If
        
        '○中間ワーク[WH_本部発注入力_中間2014]の作成処理
        If Not afInsertInterWork(xlngHaisouPatternCd, xlngNouhinDateWeek, xlngNouhinDateWeekNumber, xblnNouhinDateIsHoliday) Then
            Exit Function
        End If
        
        
        '○中間ワークから、[WH_発注入力更新2014]への登録
        If Not afInsertWorkFromInterWork() Then
            Exit Function
        End If
    Next
    
    '○[WH_発注入力更新2014]の更新
    If Not afInsertWork_UPDATE() Then
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch = True
    
End Function

Function afIsHoliday(ByVal vstrDate, ByRef rblnIsHoliday)
'************************************************************************
'*  関数名      : Function afIsHoliday
'*  機能概要    : 祝祭日判定
'*  引数        : ByVal vstrDate      : 判定する年月日(IN)
'*              : ByRef rblnIsHoliday : 祝祭日の場合True(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afIsHoliday = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT * FROM [M_祝祭日] WITH(NOLOCK) WHERE [年月日] = ?"
    Call xParameterList.AddVarchar(vstrDate, 10)    '年月日, varchar(10)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsHoliday(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnIsHoliday = True
    Case SQL_DATA_NONE
        rblnIsHoliday = False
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
    Set xParameterList = Nothing
    
    afIsHoliday = True
    
End Function

Function afInsertTenpoWork()
'************************************************************************
'*  関数名      : Function afInsertTenpoWork
'*  機能概要    : 処理対象店舗ワーク[WH_本部発注入力_対象店舗2014]の作成（処理対象店舗部門の存在チェック）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xObjArgument
    Dim xDBResult
    
    afInsertTenpoWork = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_本部発注入力_対象店舗2014]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[地区CD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    xSql = xSql & ",[M_店舗].[企業CD]"
    xSql = xSql & ",[M_店舗].[店舗CD]"
    If aplngShiiresaki > 0 Then
        xSql = xSql & ",ISNULL([M_仕入先営業所設定].[営業所CD], 0) AS 営業所CD"
    Else
        xSql = xSql & ",-1 AS [営業所CD]"
    End If
    If aplngHaisou > 0 Then
        xSql = xSql & ",[M_店舗].[地区CD]"
    Else
        xSql = xSql & ",-1 AS [地区CD]"
    End If
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    If aplngShiiresaki > 0 Then
        xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
        xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0) '仕入先CD, numeric(8,0)
    End If
    'WHERE句
    '・食材指定
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    xSql = xSql & " WHERE 店舗使用食材.[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND 店舗使用食材.[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " AND 店舗使用食材.[企業食材CD] = ?"
    xSql = xSql & " AND 店舗使用食材.[開始日] <= ?"
    xSql = xSql & " AND 店舗使用食材.[終了日] > ?"
    xSql = xSql & " AND 店舗使用食材.[取扱終了日] >= ?"
    xSql = xSql & " AND (店舗使用食材.半製品区分 = 0 OR (店舗使用食材.半製品区分 = 1 AND (店舗使用食材.配送部門CD <> 0 OR 店舗使用食材.配送区分 <> 0 )))"
    Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)  '企業食材CD, varchar(13)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日, varchar(10)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '取扱終了日, varchar(10)
    If aplngShiiresaki > 0 Then
        xSql = xSql & " AND 店舗使用食材.[仕入先CD] = ?"
        xSql = xSql & " AND 店舗使用食材.[発注配送部門CD] IN (0, [M_店舗].[店舗CD])"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)   '仕入先CD, numeric(8,0)
    End If
    If aplngHaisou > 0 Then
        xSql = xSql & " AND 店舗使用食材.[配送部門CD] = ?"
        Call xParameterList.AddNumeric(aplngHaisou, 4, 0)       '配送部門CD, numeric(4,0)
    End If
    xSql = xSql & ")"
    Set xObjArgument = Nothing
    '・仕入先
    If aplngShiiresaki > 0 Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = ?"
        xSql = xSql & " AND [M_店舗仕入先選択].[取引終了日] >= ? "
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)   '仕入先CD, numeric(8,0)
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '取引終了日, varchar(10)
    End If
    '・店舗名
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrTenpo, xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
    xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    xSql = xSql & ")"
    '・業態名
    If InStr("," & apstrGyotai & ",", ",0,") = 0 Then
        xSql = xSql & " AND ? LIKE '%,' + CONVERT(varchar, [M_店舗].[業態CD]) + ',%'"
        Call xParameterList.AddVarchar("," & apstrGyotai & ",", Len(apstrGyotai)+2)
    End If
    '・地区名
    If InStr("," & apstrChiku & ",", ",0,") = 0 Then
        xSql = xSql & " AND ? LIKE '%,' + CONVERT(varchar, [M_店舗].[地区CD]) + ',%'"
        Call xParameterList.AddVarchar("," & apstrChiku & ",", Len(apstrChiku)+2)
    End If
    '・部門設定なし
    If apblnOnlyNoBumon Then
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_部門] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_部門].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_部門].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_部門].[終了日付] >= ?"
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日付, varchar(10)
        xSql = xSql & ")"
    ElseIf (apstrBumonCdFrom <> "" Or apstrBumonCdTo <> "" Or apstrBumonCd <> "" Or apstrBumonName <> "") Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_部門] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_部門].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_部門].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_部門].[終了日付] >= ?"
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日付, varchar(10)
        '・部門コード
        Select Case aplngBumonCdShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrBumonCdFrom <> "" Then
                xSql = xSql & " AND [M_部門].[部門CD] = ?"
                Call xParameterList.AddNumeric(apstrBumonCdFrom, 4, 0) '部門CD, numeric(4,0)
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrBumonCdFrom <> "" Then
                xSql = xSql & " AND CONVERT(VARCHAR, [M_部門].[部門CD]) LIKE ?"
                Call xParameterList.AddVarchar(apstrBumonCdFrom & "%", 5)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrBumonCdFrom <> "" Then
                xSql = xSql & " AND [M_部門].[部門CD] >= ?"
                Call xParameterList.AddNumeric(apstrBumonCdFrom, 4, 0) '部門CD, numeric(4,0)
            End If
            If apstrBumonCdTo <> "" Then
                xSql = xSql & " AND [M_部門].[部門CD] <= ?"
                Call xParameterList.AddNumeric(apstrBumonCdTo, 4, 0) '部門CD, numeric(4,0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrBumonCd <> "" Then
                xSql = xSql & " AND ? LIKE '%,' + CONVERT(varchar, [M_部門].[部門CD]) + ',%'"
                Call xParameterList.AddVarchar("," & apstrBumonCd & ",", Len(apstrBumonCd)+2)
            End If
        End Select
        '・部門名称
        If apstrBumonName <> "" Then
            xSql = xSql & " AND ([M_部門].[部門名称] LIKE ? OR [M_部門].[部門ｶﾅ名称] LIKE ?)"
            Call xParameterList.AddVarchar("%" & apstrBumonName & "%", 52)    '部門名称, varchar(50)
            Call xParameterList.AddVarchar("%" & apstrBumonName & "%", 52)    '部門ｶﾅ名称, varchar(50)
        End If
        xSql = xSql & ")"
    End If
    '・オーダーブック
    If apblnWithoutNoOrderbook Then
        xSql = xSql & " AND (EXISTS "
        xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
        xSql = xSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
        xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
        xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
        xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = ?"
        xSql = xSql & " AND [M_発注分類].[使用開始日] <= ?"
        xSql = xSql & " AND [M_発注分類].[使用終了日] >= ?"
        xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 1)"
        xSql = xSql & ")"
        xSql = xSql & " OR EXISTS "
        xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
        xSql = xSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
        xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
        xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
        xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = [M_店舗].[業態CD]"
        xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = ?"
        xSql = xSql & " AND [M_業態発注分類].[使用開始日] <= ?"
        xSql = xSql & " AND [M_業態発注分類].[使用終了日] >= ?"
        xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 1)"
        xSql = xSql & ")"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)      '企業食材CD, varchar(13)
        Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用開始日, varchar(10)
        Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用終了日, varchar(10)
        Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)      '企業食材CD, varchar(13)
        Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用開始日, varchar(10)
        Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用終了日, varchar(10)
    End If
    If apstrKensakuType = "imgCmdOrderEnteredSearch" Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [H_発注F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [H_発注F].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [H_発注F].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [H_発注F].[納品日] = ?"
        xSql = xSql & " AND [H_発注F].[企業食材CD] = ?"
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '納品日, varchar(10)
        Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)  '企業食材CD, varchar(13)
        xSql = xSql & ")"
    End If
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTenpoWork(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt > 0 Then
            'OK
            afInsertTenpoWork = True
        Else
            '発注可能な店舗がありませんでした。
            aplngResultCode = P_CON_RESULT_CODE_NO_TENPO
        End If
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetListOfHaisouPattern(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afGetListOfHaisouPattern
'*  機能概要    : 配送パターンCDリストの取得
'*  引数        : ByRef rDBResult : 配送パターンCDリストのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xObjArgument
    
    afGetListOfHaisouPattern = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " 店舗使用食材.配送パターンCD"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_HaisoPatternCd = True
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrTenpo, xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.[企業CD] = 店舗使用食材.[企業CD]"
    xSql = xSql & " AND WK_店舗.[店舗CD] = 店舗使用食材.[店舗CD]"
    xSql = xSql & ")"
    xSql = xSql & " AND 店舗使用食材.[企業食材CD] = ?"
    xSql = xSql & " AND 店舗使用食材.[開始日] <= ?"
    xSql = xSql & " AND 店舗使用食材.[終了日] > ?"
    xSql = xSql & " AND 店舗使用食材.[取扱終了日] >= ?"
    Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)  '企業食材CD, varchar(13)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日, varchar(10)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '取扱終了日, varchar(10)
    If aplngHaisouPattern >= 0 Then
        xSql = xSql & " AND 店舗使用食材.[配送パターンCD] = ?"
        Call xParameterList.AddNumeric(aplngHaisouPattern, 4, 0) '配送パターンCD, numeric(4,0)
    End If
    Set xObjArgument = Nothing
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afGetListOfHaisouPattern(kensakuLoad_meisai.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        'OK
        afGetListOfHaisouPattern = True
    Case SQL_DATA_NONE
        '発注可能な配送パターンがありませんでした。
        aplngResultCode = P_CON_RESULT_CODE_NO_HAISOU_PATTERN
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteInterWork()
'************************************************************************
'*  関数名      : Function afDeleteInterWork
'*  機能概要    : 中間ワーク[WH_本部発注入力_中間2014]の事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteInterWork = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_本部発注入力_中間2014] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInterWork(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteInterWork = True
    Case Else
        'SQL_NG
        afDeleteInterWork = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertInterWork(ByVal vlngHaisouPatternCd, ByVal vlngNouhinDateWeek, ByVal vlngNouhinDateWeekNumber, ByVal vblnNouhinDateIsHoliday)
'************************************************************************
'*  関数名      : Function afInsertInterWork
'*  機能概要    : 中間ワーク[WH_本部発注入力_中間2014]の作成処理
'*  引数        : ByVal vlngHaisouPatternCd      : 配送パターンCD
'*              : ByVal vlngNouhinDateWeek       : 納品日曜日区分
'*              : ByVal vlngNouhinDateWeekNumber : 納品日第？○曜日
'*              : ByVal vblnNouhinDateIsHoliday  : 納品日が祝祭日か否か
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    
    afInsertInterWork = False
    
    '○中間ワーク[WH_本部発注入力_中間2014]の作成
    If Not afInsertInterWork_INSERT(vlngHaisouPatternCd, vlngNouhinDateWeek, vblnNouhinDateIsHoliday) Then
        Exit Function
    End If
    
    '○臨時設定情報の中間ワーク登録
    If Not afInsertInterWork_UPDATE_SpecialSetting(vlngHaisouPatternCd) Then
        Exit Function
    End If
    
    '○配送休日設定情報の中間ワーク登録
    If Not afInsertInterWork_UPDATE_HaisouShutdown(vlngNouhinDateWeek, vlngNouhinDateWeekNumber) Then
        Exit Function
    End If
    
    '○発注日の導出・発注曜日の算出
    If Not afInsertInterWork_UPDATE_HaisouDate() Then
        Exit Function
    End If
    
    '○発注締時間の導出
    If Not afInsertInterWork_UPDATE_HaisouShimeTime() Then
        Exit Function
    End If
    
    '○発注可否判定
    If Not afInsertInterWork_UPDATE_HacchuAvailability() Then
        Exit Function
    End If
    
    afInsertInterWork = True
    
End Function

Function afInsertInterWork_INSERT(ByVal vlngHaisouPatternCd, ByVal vlngNouhinDateWeek, ByVal vblnNouhinDateIsHoliday)
'************************************************************************
'*  関数名      : Function afInsertInterWork_INSERT
'*  機能概要    : 中間ワーク[WH_本部発注入力_中間2014]の作成
'*  引数        : ByVal vlngHaisouPatternCd      : 配送パターンCD
'*              : ByVal vlngNouhinDateWeek       : 納品日曜日区分
'*              : ByVal vblnNouhinDateIsHoliday  : 納品日が祝祭日か否か
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertInterWork_INSERT = False
    
    Set xParameterList = New ParameterList
    'SQL文([1] 店舗CD≠０を中間ワークに登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_本部発注入力_中間2014]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[仕入先配送部門CD]"
    xSql = xSql & ",[営業所地区CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[リードタイム]"
    xSql = xSql & ",[祝祭日休業フラグ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.[SESSIONID]"
    xSql = xSql & ",TMP.[作成日時]"
    xSql = xSql & ",TMP.[サーバー名]"
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & ",TMP.[仕入先配送部門CD]"
    xSql = xSql & ",TMP.[営業所地区CD]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",? AS [納品日]"
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)       '<納品日, varchar(10),>
    xSql = xSql & ",CASE ?"
    xSql = xSql & " WHEN 1 THEN TMP.[納品日1]"
    xSql = xSql & " WHEN 2 THEN TMP.[納品日2]"
    xSql = xSql & " WHEN 3 THEN TMP.[納品日3]"
    xSql = xSql & " WHEN 4 THEN TMP.[納品日4]"
    xSql = xSql & " WHEN 5 THEN TMP.[納品日5]"
    xSql = xSql & " WHEN 6 THEN TMP.[納品日6]"
    xSql = xSql & " WHEN 7 THEN TMP.[納品日7]"
    xSql = xSql & " END AS [リードタイム]"
    Call xParameterList.AddNumeric(vlngNouhinDateWeek, 1, 0)    '<納品日曜日区分, numeric(1,0),>
    If vblnNouhinDateIsHoliday Then
        xSql = xSql & ",CASE WHEN TMP.[祝祭日休業設定] = 1 THEN 1 ELSE 0 END AS [祝祭日休業フラグ]"
    Else
        xSql = xSql & ",0 AS [祝祭日休業フラグ]"
    End If
    xSql = xSql & " FROM "
    
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象店舗.[SESSIONID]"
        xSql = xSql & ",対象店舗.[作成日時]"
        xSql = xSql & ",対象店舗.[サーバー名]"
        xSql = xSql & ",対象店舗.[企業CD]"
        xSql = xSql & ",対象店舗.[店舗CD]"
        xSql = xSql & ",対象店舗.[営業所CD] AS [営業所地区CD]"
        xSql = xSql & ",配送基本.[仕入先CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",配送基本.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",配送基本.[納品日1]"
        xSql = xSql & ",配送基本.[納品日2]"
        xSql = xSql & ",配送基本.[納品日3]"
        xSql = xSql & ",配送基本.[納品日4]"
        xSql = xSql & ",配送基本.[納品日5]"
        xSql = xSql & ",配送基本.[納品日6]"
        xSql = xSql & ",配送基本.[納品日7]"
        xSql = xSql & ",配送基本.[祝祭日休業設定]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象店舗.[店舗CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 配送基本.[営業所CD] DESC"
        xSql = xSql & ") AS 店舗別順位"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] AS 対象店舗 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_配送基本2014] AS 配送基本 WITH(NOLOCK)"
        xSql = xSql & " ON 配送基本.[企業CD] = 対象店舗.[企業CD]"
        xSql = xSql & " AND 配送基本.[店舗CD] = 対象店舗.[店舗CD]"
        xSql = xSql & " AND 配送基本.[営業所CD] IN (0, 対象店舗.[営業所CD])"
        xSql = xSql & " AND 配送基本.[仕入先CD] = ?"
        xSql = xSql & " AND 配送基本.[配送ﾊﾟﾀｰﾝCD] = ?"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)       '<仕入先CD, numeric(8,0),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        xSql = xSql & " WHERE 対象店舗.[SESSIONID] = ?"
        xSql = xSql & " AND 対象店舗.[作成日時] = ?"
        xSql = xSql & " AND 対象店舗.[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS TMP"
    End If
    
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象店舗.[SESSIONID]"
        xSql = xSql & ",対象店舗.[作成日時]"
        xSql = xSql & ",対象店舗.[サーバー名]"
        xSql = xSql & ",対象店舗.[企業CD]"
        xSql = xSql & ",対象店舗.[店舗CD]"
        xSql = xSql & ",対象店舗.[地区CD] AS [営業所地区CD]"
        xSql = xSql & ",配送基本.[配送部門CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",配送基本.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",配送基本.[納品日1]"
        xSql = xSql & ",配送基本.[納品日2]"
        xSql = xSql & ",配送基本.[納品日3]"
        xSql = xSql & ",配送基本.[納品日4]"
        xSql = xSql & ",配送基本.[納品日5]"
        xSql = xSql & ",配送基本.[納品日6]"
        xSql = xSql & ",配送基本.[納品日7]"
        xSql = xSql & ",配送基本.[祝祭日休業設定]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象店舗.[店舗CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 配送基本.[地区CD] DESC"
        xSql = xSql & ") AS 店舗別順位"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] AS 対象店舗 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_配送部門用配送基本2014] AS 配送基本 WITH(NOLOCK)"
        xSql = xSql & " ON 配送基本.[企業CD] = 対象店舗.[企業CD]"
        xSql = xSql & " AND 配送基本.[店舗CD] = 対象店舗.[店舗CD]"
        xSql = xSql & " AND 配送基本.[地区CD] IN (0, 対象店舗.[地区CD])"
        xSql = xSql & " AND 配送基本.[配送部門CD] = ?"
        xSql = xSql & " AND 配送基本.[配送ﾊﾟﾀｰﾝCD] = ?"
        Call xParameterList.AddNumeric(aplngHaisou, 4, 0)           '<配送部門CD, numeric(4,0),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        xSql = xSql & " WHERE 対象店舗.[SESSIONID] = ?"
        xSql = xSql & " AND 対象店舗.[作成日時] = ?"
        xSql = xSql & " AND 対象店舗.[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS TMP"
    End If
    
    xSql = xSql & " WHERE TMP.店舗別順位 = 1"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_INSERT(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    'SQL文([2] 店舗CD＝０を中間ワークに登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_本部発注入力_中間2014]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[仕入先配送部門CD]"
    xSql = xSql & ",[営業所地区CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[リードタイム]"
    xSql = xSql & ",[祝祭日休業フラグ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.[SESSIONID]"
    xSql = xSql & ",TMP.[作成日時]"
    xSql = xSql & ",TMP.[サーバー名]"
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & ",TMP.[仕入先配送部門CD]"
    xSql = xSql & ",TMP.[営業所地区CD]"
    xSql = xSql & ",0 AS [店舗CD]"
    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",? AS [納品日]"
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)       '<納品日, varchar(10),>
    xSql = xSql & ",TMP.[リードタイム]"
    xSql = xSql & ",TMP.[祝祭日休業フラグ]"
    xSql = xSql & " FROM "
    
    If aplngShiiresaki > 0 Then
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象営業所地区.[SESSIONID]"
        xSql = xSql & ",対象営業所地区.[作成日時]"
        xSql = xSql & ",対象営業所地区.[サーバー名]"
        xSql = xSql & ",対象営業所地区.[企業CD]"
        xSql = xSql & ",対象営業所地区.[営業所CD] AS [営業所地区CD]"
        xSql = xSql & ",配送基本.[仕入先CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",配送基本.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",CASE ?"
        xSql = xSql & " WHEN 1 THEN 配送基本.[納品日1]"
        xSql = xSql & " WHEN 2 THEN 配送基本.[納品日2]"
        xSql = xSql & " WHEN 3 THEN 配送基本.[納品日3]"
        xSql = xSql & " WHEN 4 THEN 配送基本.[納品日4]"
        xSql = xSql & " WHEN 5 THEN 配送基本.[納品日5]"
        xSql = xSql & " WHEN 6 THEN 配送基本.[納品日6]"
        xSql = xSql & " WHEN 7 THEN 配送基本.[納品日7]"
        xSql = xSql & " END AS [リードタイム]"
        Call xParameterList.AddNumeric(vlngNouhinDateWeek, 1, 0)    '<納品日曜日区分, numeric(1,0),>
        If vblnNouhinDateIsHoliday Then
            xSql = xSql & ",CASE WHEN 配送基本.[祝祭日休業設定] = 1 THEN 1 ELSE 0 END AS [祝祭日休業フラグ]"
        Else
            xSql = xSql & ",0 AS [祝祭日休業フラグ]"
        End If
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象営業所地区.[営業所CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 配送基本.[営業所CD] DESC"
        xSql = xSql & ") AS 営業所地区別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = [WH_本部発注入力_対象店舗2014].[店舗CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象営業所地区"
        xSql = xSql & " INNER JOIN [M_配送基本2014] AS 配送基本 WITH(NOLOCK)"
        xSql = xSql & " ON 配送基本.[企業CD] = 対象営業所地区.[企業CD]"
        xSql = xSql & " AND 配送基本.[店舗CD] = 0"
        xSql = xSql & " AND 配送基本.[営業所CD] IN (0, 対象営業所地区.[営業所CD])"
        xSql = xSql & " WHERE 配送基本.[仕入先CD] = ?"
        xSql = xSql & " AND 配送基本.[配送ﾊﾟﾀｰﾝCD] = ?"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)       '<仕入先CD, numeric(8,0),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        xSql = xSql & ") AS TMP"
    End If
    If aplngHaisou > 0 Then
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象営業所地区.[SESSIONID]"
        xSql = xSql & ",対象営業所地区.[作成日時]"
        xSql = xSql & ",対象営業所地区.[サーバー名]"
        xSql = xSql & ",対象営業所地区.[企業CD]"
        xSql = xSql & ",対象営業所地区.[地区CD] AS [営業所地区CD]"
        xSql = xSql & ",配送基本.[配送部門CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",配送基本.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",CASE ?"
        xSql = xSql & " WHEN 1 THEN 配送基本.[納品日1]"
        xSql = xSql & " WHEN 2 THEN 配送基本.[納品日2]"
        xSql = xSql & " WHEN 3 THEN 配送基本.[納品日3]"
        xSql = xSql & " WHEN 4 THEN 配送基本.[納品日4]"
        xSql = xSql & " WHEN 5 THEN 配送基本.[納品日5]"
        xSql = xSql & " WHEN 6 THEN 配送基本.[納品日6]"
        xSql = xSql & " WHEN 7 THEN 配送基本.[納品日7]"
        xSql = xSql & " END AS [リードタイム]"
        Call xParameterList.AddNumeric(vlngNouhinDateWeek, 1, 0)    '<納品日曜日区分, numeric(1,0),>
        If vblnNouhinDateIsHoliday Then
            xSql = xSql & ",CASE WHEN 配送基本.[祝祭日休業設定] = 1 THEN 1 ELSE 0 END AS [祝祭日休業フラグ]"
        Else
            xSql = xSql & ",0 AS [祝祭日休業フラグ]"
        End If
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象営業所地区.[地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 配送基本.[地区CD] DESC"
        xSql = xSql & ") AS 営業所地区別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = [WH_本部発注入力_対象店舗2014].[店舗CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象営業所地区"
        xSql = xSql & " INNER JOIN [M_配送部門用配送基本2014] AS 配送基本 WITH(NOLOCK)"
        xSql = xSql & " ON 配送基本.[企業CD] = 対象営業所地区.[企業CD]"
        xSql = xSql & " AND 配送基本.[店舗CD] = 0"
        xSql = xSql & " AND 配送基本.[地区CD] IN (0, 対象営業所地区.[地区CD])"
        xSql = xSql & " WHERE 配送基本.[配送部門CD] = ?"
        xSql = xSql & " AND 配送基本.[配送ﾊﾟﾀｰﾝCD] = ?"
        Call xParameterList.AddNumeric(aplngHaisou, 4, 0)           '<配送部門CD, numeric(4,0),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        xSql = xSql & ") AS TMP"
    End If
    
    xSql = xSql & " WHERE TMP.営業所地区別順位 = 1"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_INSERT(kensakuLoad_meisai.asp)")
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
    Set xParameterList = Nothing
    
    afInsertInterWork_INSERT = True
    
End Function

Function afInsertInterWork_UPDATE_SpecialSetting(ByVal vlngHaisouPatternCd)
'************************************************************************
'*  関数名      : Function afInsertInterWork_UPDATE_SpecialSetting
'*  機能概要    : 臨時設定情報の中間ワーク登録
'*  引数        : ByVal vlngHaisouPatternCd      : 配送パターンCD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertInterWork_UPDATE_SpecialSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文([1] 中間ワークに無い店舗CD≠０の臨時設定を中間ワークに登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_本部発注入力_中間2014]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[仕入先配送部門CD]"
    xSql = xSql & ",[営業所地区CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[リードタイム]"
    xSql = xSql & ",[祝祭日休業フラグ]"
    xSql = xSql & ",[臨時設定有無]"
    xSql = xSql & ",[臨時設定休業フラグ]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.[SESSIONID]"
    xSql = xSql & ",TMP.[作成日時]"
    xSql = xSql & ",TMP.[サーバー名]"
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & ",TMP.[仕入先配送部門CD]"
    xSql = xSql & ",TMP.[営業所地区CD]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & ",? AS [配送ﾊﾟﾀｰﾝCD]"
    Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
    xSql = xSql & ",TMP.[納品日]"
    xSql = xSql & ",-1 AS [リードタイム]"
    xSql = xSql & ",0 AS [祝祭日休業フラグ]"
    xSql = xSql & ",1 AS [臨時設定有無]"
    xSql = xSql & ",TMP.[臨時設定休業フラグ]"
    xSql = xSql & ",TMP.[発注日]"
    xSql = xSql & " FROM "
    
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象店舗.[SESSIONID]"
        xSql = xSql & ",対象店舗.[作成日時]"
        xSql = xSql & ",対象店舗.[サーバー名]"
        xSql = xSql & ",対象店舗.[企業CD]"
        xSql = xSql & ",対象店舗.[店舗CD]"
        xSql = xSql & ",対象店舗.[営業所CD] AS [営業所地区CD]"
        xSql = xSql & ",臨時設定.[仕入先CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",臨時設定.[日付] AS [納品日]"
        xSql = xSql & ",CASE WHEN 臨時設定.[休日区分] = 0 THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象店舗.[店舗CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[営業所CD] DESC"
        xSql = xSql & ",臨時設定.[企業CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[休日区分] DESC"
        xSql = xSql & ") AS 店舗別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = [WH_本部発注入力_対象店舗2014].[店舗CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象店舗"
        xSql = xSql & " INNER JOIN [M_仕入先ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[仕入先CD] = ?"
        xSql = xSql & " AND 臨時設定.[営業所CD] IN (0, 対象店舗.[営業所CD])"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 対象店舗.[店舗CD]"
        xSql = xSql & " AND 臨時設定.[日付] = ?"
        xSql = xSql & " AND 臨時設定.[企業CD] IN (0, 対象店舗.[企業CD])"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, ?)"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)       '<仕入先CD, numeric(8,0),>
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)        '<納品日, varchar(10),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        xSql = xSql & ") AS TMP"
    End If
    
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象店舗.[SESSIONID]"
        xSql = xSql & ",対象店舗.[作成日時]"
        xSql = xSql & ",対象店舗.[サーバー名]"
        xSql = xSql & ",対象店舗.[企業CD]"
        xSql = xSql & ",対象店舗.[店舗CD]"
        xSql = xSql & ",対象店舗.[地区CD] AS [営業所地区CD]"
        xSql = xSql & ",臨時設定.[配送部門CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",臨時設定.[納品日]"
        xSql = xSql & ",CASE WHEN 臨時設定.[発注日] = '' THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象店舗.[店舗CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[地区CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[発注日] DESC"
        xSql = xSql & ") AS 店舗別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = [WH_本部発注入力_対象店舗2014].[店舗CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象店舗"
        xSql = xSql & " INNER JOIN [M_配送ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[企業CD] = 対象店舗.[企業CD]"
        xSql = xSql & " AND 臨時設定.[配送部門CD] = ?"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, ?)"
        xSql = xSql & " AND 臨時設定.[納品日] = ?"
        xSql = xSql & " AND 臨時設定.[地区CD] IN (0, 対象店舗.[地区CD])"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 対象店舗.[店舗CD]"
        Call xParameterList.AddNumeric(aplngHaisou, 4, 0)           '<配送部門CD, numeric(4,0),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)        '<納品日, varchar(10),>
        xSql = xSql & ") AS TMP"
    End If
    
    xSql = xSql & " WHERE TMP.店舗別順位 = 1"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_SpecialSetting(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    
    'SQL文([2] 中間ワークに無い店舗CD＝０の臨時設定を中間ワークに登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_本部発注入力_中間2014]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[仕入先配送部門CD]"
    xSql = xSql & ",[営業所地区CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[リードタイム]"
    xSql = xSql & ",[祝祭日休業フラグ]"
    xSql = xSql & ",[臨時設定有無]"
    xSql = xSql & ",[臨時設定休業フラグ]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.[SESSIONID]"
    xSql = xSql & ",TMP.[作成日時]"
    xSql = xSql & ",TMP.[サーバー名]"
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & ",TMP.[仕入先配送部門CD]"
    xSql = xSql & ",TMP.[営業所地区CD]"
    xSql = xSql & ",0 AS [店舗CD]"
    xSql = xSql & ",? AS [配送ﾊﾟﾀｰﾝCD]"
    Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
    xSql = xSql & ",TMP.[納品日]"
    xSql = xSql & ",-1 AS [リードタイム]"
    xSql = xSql & ",0 AS [祝祭日休業フラグ]"
    xSql = xSql & ",1 AS [臨時設定有無]"
    xSql = xSql & ",TMP.[臨時設定休業フラグ]"
    xSql = xSql & ",TMP.[発注日]"
    xSql = xSql & " FROM "
    
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象営業所地区.[SESSIONID]"
        xSql = xSql & ",対象営業所地区.[作成日時]"
        xSql = xSql & ",対象営業所地区.[サーバー名]"
        xSql = xSql & ",対象営業所地区.[企業CD]"
        xSql = xSql & ",対象営業所地区.[営業所CD] AS [営業所地区CD]"
        xSql = xSql & ",臨時設定.[仕入先CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",臨時設定.[日付] AS [納品日]"
        xSql = xSql & ",CASE WHEN 臨時設定.[休日区分] = 0 THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象営業所地区.[営業所CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[営業所CD] DESC"
        xSql = xSql & ",臨時設定.[企業CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[休日区分] DESC"
        xSql = xSql & ") AS 営業所地区別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [店舗CD] = 0"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = 0"
        xSql = xSql & " AND 中間ワーク.[営業所地区CD] = [WH_本部発注入力_対象店舗2014].[営業所CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象営業所地区"
        xSql = xSql & " INNER JOIN [M_仕入先ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[仕入先CD] = ?"
        xSql = xSql & " AND 臨時設定.[営業所CD] IN (0, 対象営業所地区.[営業所CD])"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 0"
        xSql = xSql & " AND 臨時設定.[日付] = ?"
        xSql = xSql & " AND 臨時設定.[企業CD] IN (0, 対象営業所地区.[企業CD])"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, ?)"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)       '<仕入先CD, numeric(8,0),>
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)        '<納品日, varchar(10),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        xSql = xSql & ") AS TMP"
    End If
    
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 対象営業所地区.[SESSIONID]"
        xSql = xSql & ",対象営業所地区.[作成日時]"
        xSql = xSql & ",対象営業所地区.[サーバー名]"
        xSql = xSql & ",対象営業所地区.[企業CD]"
        xSql = xSql & ",対象営業所地区.[地区CD] AS [営業所地区CD]"
        xSql = xSql & ",臨時設定.[配送部門CD] AS [仕入先配送部門CD]"
        xSql = xSql & ",臨時設定.[納品日]"
        xSql = xSql & ",CASE WHEN 臨時設定.[発注日] = '' THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象営業所地区.[地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[地区CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[発注日] DESC"
        xSql = xSql & ") AS 営業所地区別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [店舗CD] = 0"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = 0"
        xSql = xSql & " AND 中間ワーク.[営業所地区CD] = [WH_本部発注入力_対象店舗2014].[地区CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象営業所地区"
        xSql = xSql & " INNER JOIN [M_配送ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[企業CD] = 対象営業所地区.[企業CD]"
        xSql = xSql & " AND 臨時設定.[配送部門CD] = ?"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, ?)"
        xSql = xSql & " AND 臨時設定.[納品日] = ?"
        xSql = xSql & " AND 臨時設定.[地区CD] IN (0, 対象営業所地区.[地区CD])"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 0"
        Call xParameterList.AddNumeric(aplngHaisou, 4, 0)           '<配送部門CD, numeric(4,0),>
        Call xParameterList.AddNumeric(vlngHaisouPatternCd, 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)        '<納品日, varchar(10),>
        xSql = xSql & ") AS TMP"
    End If
    
    xSql = xSql & " WHERE TMP.営業所地区別順位 = 1"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_SpecialSetting(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    
    'SQL文([3] 臨時設定(企業)の内容で中間ワークを更新 ※企業設定が無ければ空撃ち)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [臨時設定有無] = 1"
    xSql = xSql & ",[臨時設定休業フラグ] = TMP.臨時設定休業フラグ"
    xSql = xSql & ",[発注日] = TMP.発注日"
    xSql = xSql & " FROM "
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",CASE WHEN 臨時設定.[休日区分] = 0 THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(ORDER BY"
        xSql = xSql & " 臨時設定.[企業CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[休日区分] DESC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_仕入先ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[仕入先CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 臨時設定.[営業所CD] = 0"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 0"
        xSql = xSql & " AND 臨時設定.[日付] = 中間ワーク.[納品日]"
        xSql = xSql & " AND 臨時設定.[企業CD] IN (0, 中間ワーク.[企業CD])"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & ") AS TMP"
    End If
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",CASE WHEN 臨時設定.[発注日] = '' THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(ORDER BY"
        xSql = xSql & " 臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[発注日] DESC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_配送ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[企業CD] = 中間ワーク.[企業CD]"
        xSql = xSql & " AND 臨時設定.[配送部門CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " AND 臨時設定.[納品日] = 中間ワーク.[納品日]"
        xSql = xSql & " AND 臨時設定.[地区CD] = 0"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 0"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & ") AS TMP"
    End If
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[店舗CD] = TMP.[店舗CD]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[営業所地区CD] = TMP.[営業所地区CD]"
    xSql = xSql & " AND TMP.順位 = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_SpecialSetting(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    
    'SQL文([4] 臨時設定(営業所地区)の内容で中間ワークを更新 ※営業所地区設定が無ければ空撃ち)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [臨時設定有無] = 1"
    xSql = xSql & ",[臨時設定休業フラグ] = TMP.臨時設定休業フラグ"
    xSql = xSql & ",[発注日] = TMP.発注日"
    xSql = xSql & " FROM "
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",CASE WHEN 臨時設定.[休日区分] = 0 THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[店舗CD] DESC"
        xSql = xSql & ",臨時設定.[営業所CD] DESC"
        xSql = xSql & ",臨時設定.[企業CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[休日区分] DESC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_仕入先ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[仕入先CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 臨時設定.[営業所CD] = 中間ワーク.[営業所地区CD]"
        xSql = xSql & " AND 臨時設定.[営業所CD] > 0"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 0"
        xSql = xSql & " AND 臨時設定.[日付] = 中間ワーク.[納品日]"
        xSql = xSql & " AND 臨時設定.[企業CD] IN (0, 中間ワーク.[企業CD])"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & ") AS TMP"
    End If
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",CASE WHEN 臨時設定.[発注日] = '' THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[店舗CD] DESC"
        xSql = xSql & ",臨時設定.[地区CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[発注日] DESC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_配送ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[企業CD] = 中間ワーク.[企業CD]"
        xSql = xSql & " AND 臨時設定.[配送部門CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " AND 臨時設定.[納品日] = 中間ワーク.[納品日]"
        xSql = xSql & " AND 臨時設定.[地区CD] = 中間ワーク.[営業所地区CD]"
        xSql = xSql & " AND 臨時設定.[地区CD] > 0"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 0"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & ") AS TMP"
    End If
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[店舗CD] = TMP.[店舗CD]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[営業所地区CD] = TMP.[営業所地区CD]"
    xSql = xSql & " AND TMP.順位 = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_SpecialSetting(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    
    'SQL文([5] 臨時設定(店舗)の内容で中間ワークを更新 ※店舗設定が無ければ空撃ち)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [臨時設定有無] = 1"
    xSql = xSql & ",[臨時設定休業フラグ] = TMP.臨時設定休業フラグ"
    xSql = xSql & ",[発注日] = TMP.発注日"
    xSql = xSql & " FROM "
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",CASE WHEN 臨時設定.[休日区分] = 0 THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[店舗CD] DESC"
        xSql = xSql & ",臨時設定.[営業所CD] DESC"
        xSql = xSql & ",臨時設定.[企業CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[休日区分] DESC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_仕入先ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[仕入先CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 臨時設定.[営業所CD] IN (0, 中間ワーク.[営業所地区CD])"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 中間ワーク.[店舗CD]"
        xSql = xSql & " AND 臨時設定.[店舗CD] > 0"
        xSql = xSql & " AND 臨時設定.[日付] = 中間ワーク.[納品日]"
        xSql = xSql & " AND 臨時設定.[企業CD] IN (0, 中間ワーク.[企業CD])"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & ") AS TMP"
    End If
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",CASE WHEN 臨時設定.[発注日] = '' THEN 1 ELSE 0 END AS 臨時設定休業フラグ"
        xSql = xSql & ",臨時設定.[発注日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 臨時設定.[店舗CD] DESC"
        xSql = xSql & ",臨時設定.[地区CD] DESC"
        xSql = xSql & ",臨時設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ",臨時設定.[発注日] DESC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_配送ｶﾚﾝﾀﾞ] AS 臨時設定 WITH(NOLOCK)"
        xSql = xSql & " ON 臨時設定.[企業CD] = 中間ワーク.[企業CD]"
        xSql = xSql & " AND 臨時設定.[配送部門CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 臨時設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " AND 臨時設定.[納品日] = 中間ワーク.[納品日]"
        xSql = xSql & " AND 臨時設定.[地区CD] = 中間ワーク.[営業所地区CD]"
        xSql = xSql & " AND 臨時設定.[店舗CD] = 中間ワーク.[店舗CD]"
        xSql = xSql & " AND 臨時設定.[店舗CD] > 0"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & ") AS TMP"
    End If
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[店舗CD] = TMP.[店舗CD]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[営業所地区CD] = TMP.[営業所地区CD]"
    xSql = xSql & " AND TMP.順位 = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_SpecialSetting(kensakuLoad_meisai.asp)")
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
    Set xParameterList = Nothing
    
    afInsertInterWork_UPDATE_SpecialSetting = True
    
End Function

Function afInsertInterWork_UPDATE_HaisouShutdown(ByVal vlngNouhinDateWeek, ByVal vlngNouhinDateWeekNumber)
'************************************************************************
'*  関数名      : Function afInsertInterWork_UPDATE_HaisouShutdown
'*  機能概要    : 配送休日設定情報の中間ワーク登録
'*  引数        : ByVal vlngNouhinDateWeek       : 納品日曜日区分
'*              : ByVal vlngNouhinDateWeekNumber : 納品日第？○曜日
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertInterWork_UPDATE_HaisouShutdown = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [配送休業フラグ] = 1"
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[臨時設定有無] = 0"
    xSql = xSql & " AND EXISTS "
    
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT * FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " RANK() OVER (PARTITION BY [WH_本部発注入力_中間2014].[店舗CD] ORDER BY [M_配送基本2014].[店舗CD] DESC, [M_配送基本2014].[営業所CD] DESC) AS 店舗別順位"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " FROM [M_配送基本2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_配送基本2014].[企業CD] = [WH_本部発注入力_中間2014].[企業CD]"
        xSql = xSql & " AND [M_配送基本2014].[仕入先CD] = [WH_本部発注入力_中間2014].[仕入先配送部門CD]"
        xSql = xSql & " AND [M_配送基本2014].[営業所CD] IN (0, [WH_本部発注入力_中間2014].[営業所地区CD])"
        xSql = xSql & " AND [M_配送基本2014].[店舗CD] IN (0, [WH_本部発注入力_中間2014].[店舗CD])"
        xSql = xSql & " AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = [WH_本部発注入力_中間2014].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ") AS 配送基本"
        xSql = xSql & " WHERE 配送基本.店舗別順位 = 1"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_配送休日設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_配送休日設定].[企業CD] = 配送基本.[企業CD]"
        xSql = xSql & " AND [M_配送休日設定].[仕入先CD] = 配送基本.[仕入先CD]"
        xSql = xSql & " AND [M_配送休日設定].[営業所CD] = 配送基本.[営業所CD]"
        xSql = xSql & " AND [M_配送休日設定].[店舗CD] = 配送基本.[店舗CD]"
        xSql = xSql & " AND [M_配送休日設定].[配送ﾊﾟﾀｰﾝCD] = 配送基本.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " AND [M_配送休日設定].[第何曜日] = ?"
        xSql = xSql & " AND [M_配送休日設定].[曜日] = ?"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT * FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " RANK() OVER (PARTITION BY [WH_本部発注入力_中間2014].[店舗CD] ORDER BY [M_配送部門用配送基本2014].[店舗CD] DESC, [M_配送部門用配送基本2014].[地区CD] DESC) AS 店舗別順位"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[配送部門CD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " FROM [M_配送部門用配送基本2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_配送部門用配送基本2014].[企業CD] = [WH_本部発注入力_中間2014].[企業CD]"
        xSql = xSql & " AND [M_配送部門用配送基本2014].[配送部門CD] = [WH_本部発注入力_中間2014].[仕入先配送部門CD]"
        xSql = xSql & " AND [M_配送部門用配送基本2014].[地区CD] IN (0, [WH_本部発注入力_中間2014].[営業所地区CD])"
        xSql = xSql & " AND [M_配送部門用配送基本2014].[店舗CD] IN (0, [WH_本部発注入力_中間2014].[店舗CD])"
        xSql = xSql & " AND [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] = [WH_本部発注入力_中間2014].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ") AS 配送基本"
        xSql = xSql & " WHERE 配送基本.店舗別順位 = 1"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_配送部門用配送休日設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_配送部門用配送休日設定].[企業CD] = 配送基本.[企業CD]"
        xSql = xSql & " AND [M_配送部門用配送休日設定].[配送部門CD] = 配送基本.[配送部門CD]"
        xSql = xSql & " AND [M_配送部門用配送休日設定].[地区CD] = 配送基本.[地区CD]"
        xSql = xSql & " AND [M_配送部門用配送休日設定].[店舗CD] = 配送基本.[店舗CD]"
        xSql = xSql & " AND [M_配送部門用配送休日設定].[配送ﾊﾟﾀｰﾝCD] = 配送基本.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " AND [M_配送部門用配送休日設定].[第何曜日] = ?"
        xSql = xSql & " AND [M_配送部門用配送休日設定].[曜日] = ?"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    Call xParameterList.AddNumeric(vlngNouhinDateWeekNumber, 1, 0)  '<第何曜日, numeric(1,0),>
    Call xParameterList.AddNumeric(vlngNouhinDateWeek, 1, 0)        '<曜日, numeric(1,0),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HaisouShutdown(kensakuLoad_meisai.asp)")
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
    Set xParameterList = Nothing
    
    afInsertInterWork_UPDATE_HaisouShutdown = True
    
End Function

Function afInsertInterWork_UPDATE_HaisouDate()
'************************************************************************
'*  関数名      : Function afInsertInterWork_UPDATE_HaisouDate
'*  機能概要    : 発注日の導出・発注曜日の算出
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertInterWork_UPDATE_HaisouDate = False
    
    Set xParameterList = New ParameterList
    'SQL文(発注日の導出)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [発注日] = CONVERT(VARCHAR, DATEADD(dd, [WH_本部発注入力_中間2014].[リードタイム] * -1, [WH_本部発注入力_中間2014].[納品日]), 111)"
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[臨時設定有無] = 0"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[祝祭日休業フラグ] = 0"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[配送休業フラグ] = 0"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[リードタイム] >= 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HaisouDate(kensakuLoad_meisai.asp)")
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
    
    
    'SQL文(発注曜日の算出)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [発注曜日] = DATEPART(weekday, [WH_本部発注入力_中間2014].[発注日])"
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[発注日] <> ''"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HaisouDate(kensakuLoad_meisai.asp)")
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
    Set xParameterList = Nothing
    
    afInsertInterWork_UPDATE_HaisouDate = True
    
End Function

Function afInsertInterWork_UPDATE_HaisouShimeTime()
'************************************************************************
'*  関数名      : Function afInsertInterWork_UPDATE_HaisouShimeTime
'*  機能概要    : 発注締時間の導出
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertInterWork_UPDATE_HaisouShimeTime = False
    
    Set xParameterList = New ParameterList
    'SQL文([1] 中間ワークに無い店舗CD≠０の発注締時間設定について、中間ワークにレコードを作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_本部発注入力_中間2014]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[仕入先配送部門CD]"
    xSql = xSql & ",[営業所地区CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[リードタイム]"
    xSql = xSql & ",[祝祭日休業フラグ]"
    xSql = xSql & ",[臨時設定有無]"
    xSql = xSql & ",[臨時設定休業フラグ]"
    xSql = xSql & ",[配送休業フラグ]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[発注曜日]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.[SESSIONID]"
    xSql = xSql & ",TMP.[作成日時]"
    xSql = xSql & ",TMP.[サーバー名]"
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & ",TMP.[仕入先配送部門CD]"
    xSql = xSql & ",TMP.[営業所地区CD]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",TMP.[納品日]"
    xSql = xSql & ",TMP.[リードタイム]"
    xSql = xSql & ",TMP.[祝祭日休業フラグ]"
    xSql = xSql & ",TMP.[臨時設定有無]"
    xSql = xSql & ",TMP.[臨時設定休業フラグ]"
    xSql = xSql & ",TMP.[配送休業フラグ]"
    xSql = xSql & ",TMP.[発注日]"
    xSql = xSql & ",TMP.[発注曜日]"
    xSql = xSql & " FROM "
    
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 参照上位設定.[SESSIONID]"
        xSql = xSql & ",参照上位設定.[作成日時]"
        xSql = xSql & ",参照上位設定.[サーバー名]"
        xSql = xSql & ",参照上位設定.[企業CD]"
        xSql = xSql & ",参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & ",対象店舗.[営業所CD] AS [営業所地区CD]"
        xSql = xSql & ",対象店舗.[店舗CD]"
        xSql = xSql & ",参照上位設定.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",参照上位設定.[納品日]"
        xSql = xSql & ",参照上位設定.[リードタイム]"
        xSql = xSql & ",参照上位設定.[祝祭日休業フラグ]"
        xSql = xSql & ",参照上位設定.[臨時設定有無]"
        xSql = xSql & ",参照上位設定.[臨時設定休業フラグ]"
        xSql = xSql & ",参照上位設定.[配送休業フラグ]"
        xSql = xSql & ",参照上位設定.[発注日]"
        xSql = xSql & ",参照上位設定.[発注曜日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象店舗.[店舗CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 参照上位設定.[営業所地区CD] DESC"
        xSql = xSql & ") AS 店舗別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = [WH_本部発注入力_対象店舗2014].[店舗CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象店舗"
        xSql = xSql & " INNER JOIN [WH_本部発注入力_中間2014] AS 参照上位設定 WITH(NOLOCK)"
        xSql = xSql & " ON 参照上位設定.[SESSIONID] = 対象店舗.[SESSIONID]"
        xSql = xSql & " AND 参照上位設定.[作成日時] = 対象店舗.[作成日時]"
        xSql = xSql & " AND 参照上位設定.[サーバー名] = 対象店舗.[サーバー名]"
        xSql = xSql & " AND 参照上位設定.[店舗CD] = 0"
        xSql = xSql & " AND 参照上位設定.[営業所地区CD] IN (0, 対象店舗.[営業所CD])"
        xSql = xSql & " WHERE EXISTS"
        xSql = xSql & "(SELECT * FROM [M_発注締時間] AS 発注締時間設定"
        xSql = xSql & " WHERE 発注締時間設定.[企業CD] IN (0, 参照上位設定.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] = 対象店舗.[店舗CD]"
        xSql = xSql & " AND 発注締時間設定.[仕入先CD] = 参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[営業所CD] IN (0, 対象店舗.[営業所CD])"
        xSql = xSql & " AND (発注締時間設定.[発注曜日] = 参照上位設定.[発注曜日] OR 発注締時間設定.[発注日] = 参照上位設定.[発注日])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 参照上位設定.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & ")"
        xSql = xSql & ") AS TMP"
    End If
    
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 参照上位設定.[SESSIONID]"
        xSql = xSql & ",参照上位設定.[作成日時]"
        xSql = xSql & ",参照上位設定.[サーバー名]"
        xSql = xSql & ",参照上位設定.[企業CD]"
        xSql = xSql & ",参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & ",対象店舗.[地区CD] AS [営業所地区CD]"
        xSql = xSql & ",対象店舗.[店舗CD]"
        xSql = xSql & ",参照上位設定.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",参照上位設定.[納品日]"
        xSql = xSql & ",参照上位設定.[リードタイム]"
        xSql = xSql & ",参照上位設定.[祝祭日休業フラグ]"
        xSql = xSql & ",参照上位設定.[臨時設定有無]"
        xSql = xSql & ",参照上位設定.[臨時設定休業フラグ]"
        xSql = xSql & ",参照上位設定.[配送休業フラグ]"
        xSql = xSql & ",参照上位設定.[発注日]"
        xSql = xSql & ",参照上位設定.[発注曜日]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 対象店舗.[店舗CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 参照上位設定.[営業所地区CD] DESC"
        xSql = xSql & ") AS 店舗別順位"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = [WH_本部発注入力_対象店舗2014].[店舗CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象店舗"
        xSql = xSql & " INNER JOIN [WH_本部発注入力_中間2014] AS 参照上位設定 WITH(NOLOCK)"
        xSql = xSql & " ON 参照上位設定.[SESSIONID] = 対象店舗.[SESSIONID]"
        xSql = xSql & " AND 参照上位設定.[作成日時] = 対象店舗.[作成日時]"
        xSql = xSql & " AND 参照上位設定.[サーバー名] = 対象店舗.[サーバー名]"
        xSql = xSql & " AND 参照上位設定.[店舗CD] = 0"
        xSql = xSql & " AND 参照上位設定.[営業所地区CD] IN (0, 対象店舗.[地区CD])"
        xSql = xSql & " WHERE EXISTS"
        xSql = xSql & "(SELECT * FROM [M_発注締時間配送] AS 発注締時間設定"
        xSql = xSql & " WHERE 発注締時間設定.[企業CD] IN (0, 参照上位設定.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[配送部門CD] = 参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[地区CD] IN (0, 対象店舗.[地区CD])"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] = 対象店舗.[店舗CD]"
        xSql = xSql & " AND (発注締時間設定.[発注曜日] = 参照上位設定.[発注曜日] OR 発注締時間設定.[発注日] = 参照上位設定.[発注日])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 参照上位設定.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & ")"
        xSql = xSql & ") AS TMP"
    End If
    
    xSql = xSql & " WHERE TMP.店舗別順位 = 1"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HaisouShimeTime(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    
    'SQL文([2] 中間ワークに無い店舗CD＝０の発注締時間設定について、中間ワークにレコードを作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_本部発注入力_中間2014]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[仕入先配送部門CD]"
    xSql = xSql & ",[営業所地区CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[リードタイム]"
    xSql = xSql & ",[祝祭日休業フラグ]"
    xSql = xSql & ",[臨時設定有無]"
    xSql = xSql & ",[臨時設定休業フラグ]"
    xSql = xSql & ",[配送休業フラグ]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[発注曜日]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.[SESSIONID]"
    xSql = xSql & ",TMP.[作成日時]"
    xSql = xSql & ",TMP.[サーバー名]"
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & ",TMP.[仕入先配送部門CD]"
    xSql = xSql & ",TMP.[営業所地区CD]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",TMP.[納品日]"
    xSql = xSql & ",TMP.[リードタイム]"
    xSql = xSql & ",TMP.[祝祭日休業フラグ]"
    xSql = xSql & ",TMP.[臨時設定有無]"
    xSql = xSql & ",TMP.[臨時設定休業フラグ]"
    xSql = xSql & ",TMP.[配送休業フラグ]"
    xSql = xSql & ",TMP.[発注日]"
    xSql = xSql & ",TMP.[発注曜日]"
    xSql = xSql & " FROM "
    
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 参照上位設定.[SESSIONID]"
        xSql = xSql & ",参照上位設定.[作成日時]"
        xSql = xSql & ",参照上位設定.[サーバー名]"
        xSql = xSql & ",参照上位設定.[企業CD]"
        xSql = xSql & ",参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & ",対象店舗.[営業所CD] AS [営業所地区CD]"
        xSql = xSql & ",0 AS [店舗CD]"
        xSql = xSql & ",参照上位設定.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",参照上位設定.[納品日]"
        xSql = xSql & ",参照上位設定.[リードタイム]"
        xSql = xSql & ",参照上位設定.[祝祭日休業フラグ]"
        xSql = xSql & ",参照上位設定.[臨時設定有無]"
        xSql = xSql & ",参照上位設定.[臨時設定休業フラグ]"
        xSql = xSql & ",参照上位設定.[配送休業フラグ]"
        xSql = xSql & ",参照上位設定.[発注日]"
        xSql = xSql & ",参照上位設定.[発注曜日]"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = 0"
        xSql = xSql & " AND 中間ワーク.[営業所地区CD] = [WH_本部発注入力_対象店舗2014].[営業所CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象店舗"
        xSql = xSql & " INNER JOIN [WH_本部発注入力_中間2014] AS 参照上位設定 WITH(NOLOCK)"
        xSql = xSql & " ON 参照上位設定.[SESSIONID] = 対象店舗.[SESSIONID]"
        xSql = xSql & " AND 参照上位設定.[作成日時] = 対象店舗.[作成日時]"
        xSql = xSql & " AND 参照上位設定.[サーバー名] = 対象店舗.[サーバー名]"
        xSql = xSql & " AND 参照上位設定.[店舗CD] = 0"
        xSql = xSql & " AND 参照上位設定.[営業所地区CD] = 0"
        xSql = xSql & " WHERE EXISTS"
        xSql = xSql & "(SELECT * FROM [M_発注締時間] AS 発注締時間設定"
        xSql = xSql & " WHERE 発注締時間設定.[企業CD] IN (0, 参照上位設定.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] = 0"
        xSql = xSql & " AND 発注締時間設定.[仕入先CD] = 参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[営業所CD] = 対象店舗.[営業所CD]"
        xSql = xSql & " AND (発注締時間設定.[発注曜日] = 参照上位設定.[発注曜日] OR 発注締時間設定.[発注日] = 参照上位設定.[発注日])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 参照上位設定.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & ")"
        xSql = xSql & ") AS TMP"
    End If
    
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 参照上位設定.[SESSIONID]"
        xSql = xSql & ",参照上位設定.[作成日時]"
        xSql = xSql & ",参照上位設定.[サーバー名]"
        xSql = xSql & ",参照上位設定.[企業CD]"
        xSql = xSql & ",参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & ",対象店舗.[地区CD] AS [営業所地区CD]"
        xSql = xSql & ",0 AS [店舗CD]"
        xSql = xSql & ",参照上位設定.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",参照上位設定.[納品日]"
        xSql = xSql & ",参照上位設定.[リードタイム]"
        xSql = xSql & ",参照上位設定.[祝祭日休業フラグ]"
        xSql = xSql & ",参照上位設定.[臨時設定有無]"
        xSql = xSql & ",参照上位設定.[臨時設定休業フラグ]"
        xSql = xSql & ",参照上位設定.[配送休業フラグ]"
        xSql = xSql & ",参照上位設定.[発注日]"
        xSql = xSql & ",参照上位設定.[発注曜日]"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT DISTINCT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[地区CD]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = [WH_本部発注入力_対象店舗2014].[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = [WH_本部発注入力_対象店舗2014].[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = [WH_本部発注入力_対象店舗2014].[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[店舗CD] = 0"
        xSql = xSql & " AND 中間ワーク.[営業所地区CD] = [WH_本部発注入力_対象店舗2014].[地区CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 対象店舗"
        xSql = xSql & " INNER JOIN [WH_本部発注入力_中間2014] AS 参照上位設定 WITH(NOLOCK)"
        xSql = xSql & " ON 参照上位設定.[SESSIONID] = 対象店舗.[SESSIONID]"
        xSql = xSql & " AND 参照上位設定.[作成日時] = 対象店舗.[作成日時]"
        xSql = xSql & " AND 参照上位設定.[サーバー名] = 対象店舗.[サーバー名]"
        xSql = xSql & " AND 参照上位設定.[店舗CD] = 0"
        xSql = xSql & " AND 参照上位設定.[営業所地区CD] = 0"
        xSql = xSql & " WHERE EXISTS"
        xSql = xSql & "(SELECT * FROM [M_発注締時間配送] AS 発注締時間設定"
        xSql = xSql & " WHERE 発注締時間設定.[企業CD] IN (0, 参照上位設定.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[配送部門CD] = 参照上位設定.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[地区CD] = 対象店舗.[地区CD]"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] = 0"
        xSql = xSql & " AND (発注締時間設定.[発注曜日] = 参照上位設定.[発注曜日] OR 発注締時間設定.[発注日] = 参照上位設定.[発注日])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 参照上位設定.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & ")"
        xSql = xSql & ") AS TMP"
    End If
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HaisouShimeTime(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    
    'SQL文([3] 発注締時間設定(基本)の内容で中間ワークを更新 ※基本設定が無ければ空撃ち)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [発注締時間] = TMP.発注締時間"
    xSql = xSql & " FROM "
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",発注締時間設定.[発注締時間]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 発注締時間設定.[店舗CD] DESC"
        xSql = xSql & ",発注締時間設定.[営業所CD] DESC"
        xSql = xSql & ",発注締時間設定.[企業CD] DESC"
        xSql = xSql & ",発注締時間設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_発注締時間] AS 発注締時間設定 WITH(NOLOCK)"
        xSql = xSql & " ON 発注締時間設定.[企業CD] IN (0, 中間ワーク.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] IN (0, 中間ワーク.[店舗CD])"
        xSql = xSql & " AND 発注締時間設定.[仕入先CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[営業所CD] IN (0, 中間ワーク.[営業所地区CD])"
        xSql = xSql & " AND 発注締時間設定.[発注曜日] = 中間ワーク.[発注曜日]"
        xSql = xSql & " AND 発注締時間設定.[発注日] = '9999/99/99'"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & " AND 中間ワーク.[発注日] <> ''"
        xSql = xSql & ") AS TMP"
    End If
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",発注締時間設定.[発注締時間]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 発注締時間設定.[店舗CD] DESC"
        xSql = xSql & ",発注締時間設定.[地区CD] DESC"
        xSql = xSql & ",発注締時間設定.[企業CD] DESC"
        xSql = xSql & ",発注締時間設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_発注締時間配送] AS 発注締時間設定 WITH(NOLOCK)"
        xSql = xSql & " ON 発注締時間設定.[企業CD] IN (0, 中間ワーク.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[配送部門CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[地区CD] IN (0, 中間ワーク.[営業所地区CD])"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] IN (0, 中間ワーク.[店舗CD])"
        xSql = xSql & " AND 発注締時間設定.[発注曜日] = 中間ワーク.[発注曜日]"
        xSql = xSql & " AND 発注締時間設定.[発注日] = '9999/99/99'"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & " AND 中間ワーク.[発注日] <> ''"
        xSql = xSql & ") AS TMP"
    End If
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[店舗CD] = TMP.[店舗CD]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[営業所地区CD] = TMP.[営業所地区CD]"
    xSql = xSql & " AND TMP.順位 = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HaisouShimeTime(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear
    
    
    'SQL文([4] 発注締時間設定(臨時)の内容で中間ワークを更新 ※臨時設定が無ければ空撃ち)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [発注締時間] = TMP.発注締時間"
    xSql = xSql & " FROM "
    If aplngShiiresaki > 0 Then
        '（※検索条件:仕入先で仕入先選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",発注締時間設定.[発注締時間]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 発注締時間設定.[店舗CD] DESC"
        xSql = xSql & ",発注締時間設定.[営業所CD] DESC"
        xSql = xSql & ",発注締時間設定.[企業CD] DESC"
        xSql = xSql & ",発注締時間設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_発注締時間] AS 発注締時間設定 WITH(NOLOCK)"
        xSql = xSql & " ON 発注締時間設定.[企業CD] IN (0, 中間ワーク.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] IN (0, 中間ワーク.[店舗CD])"
        xSql = xSql & " AND 発注締時間設定.[仕入先CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[営業所CD] IN (0, 中間ワーク.[営業所地区CD])"
        xSql = xSql & " AND 発注締時間設定.[発注曜日] = 0"
        xSql = xSql & " AND 発注締時間設定.[発注日] = 中間ワーク.[発注日]"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & " AND 中間ワーク.[発注日] <> ''"
        xSql = xSql & ") AS TMP"
    End If
    If aplngHaisou > 0 Then
        '（※検索条件:仕入先で配送部門選択時）
        xSql = xSql & "(SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",中間ワーク.[サーバー名]"
        xSql = xSql & ",中間ワーク.[店舗CD]"
        xSql = xSql & ",中間ワーク.[営業所地区CD]"
        xSql = xSql & ",発注締時間設定.[発注締時間]"
        xSql = xSql & ",RANK() OVER "
        xSql = xSql & "(PARTITION BY 中間ワーク.[店舗CD],中間ワーク.[営業所地区CD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 発注締時間設定.[店舗CD] DESC"
        xSql = xSql & ",発注締時間設定.[地区CD] DESC"
        xSql = xSql & ",発注締時間設定.[企業CD] DESC"
        xSql = xSql & ",発注締時間設定.[配送ﾊﾟﾀｰﾝCD] ASC"
        xSql = xSql & ") AS 順位"
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] AS 中間ワーク WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_発注締時間配送] AS 発注締時間設定 WITH(NOLOCK)"
        xSql = xSql & " ON 発注締時間設定.[企業CD] IN (0, 中間ワーク.[企業CD])"
        xSql = xSql & " AND 発注締時間設定.[配送部門CD] = 中間ワーク.[仕入先配送部門CD]"
        xSql = xSql & " AND 発注締時間設定.[地区CD] IN (0, 中間ワーク.[営業所地区CD])"
        xSql = xSql & " AND 発注締時間設定.[店舗CD] IN (0, 中間ワーク.[店舗CD])"
        xSql = xSql & " AND 発注締時間設定.[発注曜日] = 0"
        xSql = xSql & " AND 発注締時間設定.[発注日] = 中間ワーク.[発注日]"
        xSql = xSql & " AND 発注締時間設定.[配送ﾊﾟﾀｰﾝCD] IN (99999, 中間ワーク.[配送ﾊﾟﾀｰﾝCD])"
        xSql = xSql & " AND 発注締時間設定.[当日納品区分] = 0"
        xSql = xSql & " WHERE 中間ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND 中間ワーク.[作成日時] = ?"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = ?"
        xSql = xSql & " AND 中間ワーク.[発注日] <> ''"
        xSql = xSql & ") AS TMP"
    End If
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[店舗CD] = TMP.[店舗CD]"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[営業所地区CD] = TMP.[営業所地区CD]"
    xSql = xSql & " AND TMP.順位 = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HaisouShimeTime(kensakuLoad_meisai.asp)")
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
    Set xParameterList = Nothing
    
    afInsertInterWork_UPDATE_HaisouShimeTime = True
    
End Function

Function afInsertInterWork_UPDATE_HacchuAvailability()
'************************************************************************
'*  関数名      : Function afInsertInterWork_UPDATE_HacchuAvailability
'*  機能概要    : 発注可否判定
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertInterWork_UPDATE_HacchuAvailability = False
    
    Set xParameterList = New ParameterList
    'SQL文(検索時発注量)
    xSql = ""
    xSql = xSql & "UPDATE [WH_本部発注入力_中間2014] SET"
    xSql = xSql & " [発注可フラグ] = CASE WHEN [WH_本部発注入力_中間2014].[発注締時間] = ''"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE"
    If True Then
        '発注締時間≠''については、発注日切替時間を考慮して締済みか否かを判定させる
        xSql = xSql & " CASE WHEN (SELECT [発注日切替時間] FROM [M_ｺﾝﾄﾛｰﾙ] WHERE [ID] = 1) >= [WH_本部発注入力_中間2014].[発注締時間]"
        xSql = xSql & " THEN"
        xSql = xSql & " (CASE WHEN [WH_本部発注入力_中間2014].[発注日] + ' ' + [WH_本部発注入力_中間2014].[発注締時間] <= LEFT(Replace(CONVERT(VARCHAR, DATEADD(dd, -1, GETDATE()), 120),'-','/'), 16) THEN 0 ELSE 1 END)"
        xSql = xSql & " ELSE"
        xSql = xSql & " (CASE WHEN [WH_本部発注入力_中間2014].[発注日] + ' ' + [WH_本部発注入力_中間2014].[発注締時間] <= LEFT(Replace(CONVERT(VARCHAR, GETDATE(), 120),'-','/'), 16) THEN 0 ELSE 1 END)"
        xSql = xSql & " END"
    End If
    xSql = xSql & " END"
    xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = ?"
    xSql = xSql & " AND [WH_本部発注入力_中間2014].[発注日] <> ''"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertInterWork_UPDATE_HacchuAvailability(kensakuLoad_meisai.asp)")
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
    Set xParameterList = Nothing
    
    afInsertInterWork_UPDATE_HacchuAvailability = True
    
End Function

Function afInsertWorkFromInterWork()
'************************************************************************
'*  関数名      : Function afInsertWorkFromInterWork
'*  機能概要    : 中間ワークから、[WH_発注入力更新2014]への登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 発注日≠""であるレコードのみを登録する
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 20.3.5   No.87 小数発注制御の改修（s-1043） By 西野
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xObjArgument
    Dim xIdx
    
    afInsertWorkFromInterWork = False
    
    Set xParameterList = New ParameterList
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_HaisoPatternCd = True
    xObjArgument.Select_BaikaItem = True
    xObjArgument.Select_HacchuAmountLimit = True
    For xIdx = 1 To 2
        'SQL文(1:店舗CD≠0のレコードを登録する, 2:店舗CD＝0のレコードを登録する)
        xSql = ""
        xSql = xSql & "INSERT INTO [WH_発注入力更新2014] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[指定科目CD]"
        xSql = xSql & ",[食材CD]"
        xSql = xSql & ",[業者食材CD]"
        xSql = xSql & ",[食材名]"
        xSql = xSql & ",[食材ｶﾅ名]"
        xSql = xSql & ",[規格]"
        xSql = xSql & ",[入数]"
        xSql = xSql & ",[発注締済量]"
        xSql = xSql & ",[ID]"
        xSql = xSql & ",[検索時発注量]"
        xSql = xSql & ",[発注量]"
        xSql = xSql & ",[発注量制限数]"
        xSql = xSql & ",[小数発注]"
        xSql = xSql & ",[発注単位]"
        xSql = xSql & ",[単価]"
        xSql = xSql & ",[金額]"
        xSql = xSql & ",[締済金額]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[配送部門CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[大分類CD]"
        xSql = xSql & ",[中分類CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[摘要CD]"
        xSql = xSql & ",[摘要文言]"
        xSql = xSql & ",[更新ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾕｰｻﾞID]"
        xSql = xSql & ",[発注可フラグ]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " 中間ワーク.[SESSIONID]"
        xSql = xSql & ",中間ワーク.[作成日時]"
        xSql = xSql & ",対象店舗.[企業CD]"
        xSql = xSql & ",対象店舗.[店舗CD]"
        xSql = xSql & ",ISNULL([M_部門].[部門CD], 0)"
        xSql = xSql & ",中間ワーク.[納品日]"
        xSql = xSql & ",? AS [指定科目CD]"
        Call xParameterList.AddNumeric(aplngKamoku, 4, 0)           '<指定科目CD, numeric(4,0),>
        xSql = xSql & ",店舗使用食材.企業食材CD AS [食材CD]"
        xSql = xSql & ",店舗使用食材.業者食材CD"
        xSql = xSql & ",店舗使用食材.企業食材名称 AS [食材名]"
        xSql = xSql & ",店舗使用食材.企業食材ｶﾅ名称 AS [食材ｶﾅ名]"
        xSql = xSql & ",店舗使用食材.規格"
        xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 0 THEN 店舗使用食材.発注入数 ELSE 店舗使用食材.本部入数 END AS [入数]"
        xSql = xSql & ",0 AS [発注締済量]"
        xSql = xSql & ",'NEW' AS [ID]"
        xSql = xSql & ",0 AS [検索時発注量]"
        xSql = xSql & ",0 AS [発注量]"
        xSql = xSql & ",店舗使用食材.発注量制限数"
        xSql = xSql & ",CASE WHEN 店舗使用食材.半製品区分 = 0"
        xSql = xSql & " THEN 店舗使用食材.小数発注"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS [小数発注]"
        xSql = xSql & ",[M_単位].[単位名称] AS [発注単位]"
        xSql = xSql & ",ROUND(CASE 店舗使用食材.半製品区分"
        xSql = xSql & " WHEN 0" '食材の場合
        xSql = xSql & " THEN "
        xSql = xSql & "(CASE WHEN 店舗使用食材.配送部門CD = 0"
        xSql = xSql & " THEN " '仕入先の場合
        xSql = xSql & "(CASE WHEN 店舗使用食材.店舗単価適用ﾌﾗｸﾞ = 1 THEN ISNULL(店舗使用食材.店舗売価, 0) ELSE ISNULL(店舗使用食材.本部売価, 0) END)"
        xSql = xSql & " ELSE (" '配送部門の場合…ベース単価 * (UP割合) + (UP金額)
        xSql = xSql & "(CASE WHEN 店舗使用食材.店舗単価適用ﾌﾗｸﾞ = 1 THEN ISNULL(店舗使用食材.店舗売価, 0) ELSE ISNULL(店舗使用食材.本部売価, 0) END)"
        xSql = xSql & " * "
        xSql = xSql & "(CASE (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価適用区分 ELSE 店舗使用食材.振替単価適用区分 END)"
        xSql = xSql & " WHEN 0 THEN (1 + (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価 ELSE 店舗使用食材.振替単価 END) * 0.01)"
        xSql = xSql & " WHEN 1 THEN 1"
        xSql = xSql & " WHEN 2 THEN 0"
        xSql = xSql & " END)"
        xSql = xSql & " + "
        xSql = xSql & "(CASE (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価適用区分 ELSE 店舗使用食材.振替単価適用区分 END)"
        xSql = xSql & " WHEN 0 THEN 0"
        xSql = xSql & " ELSE (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価 ELSE 店舗使用食材.振替単価 END)"
        xSql = xSql & " END)"
        xSql = xSql & ")"   '配送部門の場合(ココマデ)
        xSql = xSql & " END)"
        xSql = xSql & " WHEN 1" '半製品の場合…ベース単価 * (UP割合) + (UP金額)
        xSql = xSql & " THEN ("
        xSql = xSql & "(CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新半製品開始日 THEN ISNULL(店舗使用食材.新半製品原価,0) ELSE 店舗使用食材.半製品原価 END)"
        xSql = xSql & " * "
        xSql = xSql & "(CASE (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価適用区分 ELSE 店舗使用食材.振替単価適用区分 END)"
        xSql = xSql & " WHEN 0 THEN (1 + (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価 ELSE 店舗使用食材.振替単価 END) * 0.01)"
        xSql = xSql & " WHEN 1 THEN 1"
        xSql = xSql & " WHEN 2 THEN 0"
        xSql = xSql & " END)"
        xSql = xSql & " + "
        xSql = xSql & "(CASE (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価適用区分 ELSE 店舗使用食材.振替単価適用区分 END)"
        xSql = xSql & " WHEN 0 THEN 0"
        xSql = xSql & " ELSE (CASE WHEN 中間ワーク.[納品日] >= 店舗使用食材.新振替単価開始日 THEN 店舗使用食材.新振替単価 ELSE 店舗使用食材.振替単価 END)"
        xSql = xSql & " END)"
        xSql = xSql & ")"   '半製品の場合(ココマデ)
        xSql = xSql & " END, 2) AS [単価]"
        xSql = xSql & ",0 AS [金額]"
        xSql = xSql & ",0 AS [締済金額]"
        xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 0 THEN 店舗使用食材.仕入先CD ELSE 0 END AS [仕入先CD]"
        xSql = xSql & ",店舗使用食材.配送部門CD"
        xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 0 THEN [M_企業仕入先].[仕入先略称] ELSE '(配送)'+配送部門店舗.[店舗名称] END AS [仕入先名]"
        If aplngShiiresaki > 0 Then
            '（※検索条件:仕入先で仕入先選択時）
            xSql = xSql & ",中間ワーク.[営業所地区CD] AS 営業所CD"
        End If
        If aplngHaisou > 0 Then
            '（※検索条件:仕入先で配送部門選択時）
            xSql = xSql & ",0 AS 営業所CD"
        End If
        xSql = xSql & ",店舗使用食材.大分類CD"
        xSql = xSql & ",店舗使用食材.中分類CD"
        xSql = xSql & ",店舗使用食材.配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & ",店舗使用食材.配送ﾊﾟﾀｰﾝ名称"
        xSql = xSql & ",CASE WHEN 中間ワーク.[発注日] <> '' AND 中間ワーク.[発注締時間] <> '' THEN ? ELSE '' END AS [発注日]"   '発注不可でもINSERTしておき後で消す
        Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '<発注日, varchar(10),>
        xSql = xSql & ",0 AS [摘要CD]"
        xSql = xSql & ",'' AS [摘要文言]"
        xSql = xSql & ",? AS [更新ﾌﾗｸﾞ]"
        Call xParameterList.AddNumeric(0, 1, 0)                     '<更新ﾌﾗｸﾞ, numeric(1,0),>
        xSql = xSql & ",? AS [ﾕｰｻﾞID]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         '<ﾕｰｻﾞID, varchar(8),>
        xSql = xSql & ",中間ワーク.[発注可フラグ]"
        xSql = xSql & " FROM [WH_本部発注入力_対象店舗2014] AS 対象店舗 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [WH_本部発注入力_中間2014].*"
        Select Case xIdx
        Case 1
            xSql = xSql & ",RANK() OVER "
            xSql = xSql & "(PARTITION BY [WH_本部発注入力_中間2014].[店舗CD]"
            xSql = xSql & " ORDER BY"
            xSql = xSql & " [WH_本部発注入力_中間2014].[営業所地区CD] DESC"
            xSql = xSql & ") AS 店舗別順位"
        Case 2
            xSql = xSql & ",1 AS 店舗別順位"
        End Select
        xSql = xSql & " FROM [WH_本部発注入力_中間2014] WITH(NOLOCK)"
        xSql = xSql & " WHERE [WH_本部発注入力_中間2014].[SESSIONID] = ?"
        xSql = xSql & " AND [WH_本部発注入力_中間2014].[作成日時] = ?"
        xSql = xSql & " AND [WH_本部発注入力_中間2014].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(apstrServerName, 20)         '<サーバー名, varchar(20),>
        xSql = xSql & ") AS 中間ワーク"
        xSql = xSql & " ON 中間ワーク.[SESSIONID] = 対象店舗.[SESSIONID]"
        xSql = xSql & " AND 中間ワーク.[作成日時] = 対象店舗.[作成日時]"
        xSql = xSql & " AND 中間ワーク.[サーバー名] = 対象店舗.[サーバー名]"
        xSql = xSql & " AND 中間ワーク.[企業CD] = 対象店舗.[企業CD]"
        Select Case xIdx
        Case 1
            xSql = xSql & " AND 中間ワーク.[店舗CD] = 対象店舗.[店舗CD]"
        Case 2
            xSql = xSql & " AND 中間ワーク.[店舗CD] = 0"
            If aplngShiiresaki > 0 Then
                xSql = xSql & " AND 中間ワーク.[営業所地区CD] = 対象店舗.[営業所CD]"
            End If
            If aplngHaisou > 0 Then
                xSql = xSql & " AND 中間ワーク.[営業所地区CD] = 対象店舗.[地区CD]"
            End If
        End Select
        xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗].[企業CD] = 対象店舗.[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = 対象店舗.[店舗CD]"
        xSql = xSql & " INNER JOIN ("
        xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
        xSql = xSql & ") AS 店舗使用食材"
        xSql = xSql & " ON 店舗使用食材.企業CD = 対象店舗.[企業CD]"
        xSql = xSql & " AND 店舗使用食材.店舗CD = 対象店舗.[店舗CD]"
        If aplngShiiresaki > 0 Then
            '（※検索条件:仕入先で仕入先選択時）
            xSql = xSql & " AND 店舗使用食材.仕入先CD = 中間ワーク.[仕入先配送部門CD]"
        End If
        If aplngHaisou > 0 Then
            '（※検索条件:仕入先で配送部門選択時）
            xSql = xSql & " AND 店舗使用食材.配送部門CD = 中間ワーク.[仕入先配送部門CD]"
        End If
        xSql = xSql & " AND 店舗使用食材.配送ﾊﾟﾀｰﾝCD = 中間ワーク.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " AND 店舗使用食材.企業食材CD = ?"
        xSql = xSql & " AND 店舗使用食材.開始日 <= ?"
        xSql = xSql & " AND 店舗使用食材.終了日 > ?"
        xSql = xSql & " AND 店舗使用食材.[取扱終了日] >= ?"
        Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)  '企業食材CD, varchar(13)
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '開始日, varchar(10)
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日, varchar(10)
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '取扱終了日, varchar(10)
        xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
        xSql = xSql & " ON [M_部門].[企業CD] = 対象店舗.[企業CD]"
        xSql = xSql & " AND [M_部門].[店舗CD] = 対象店舗.[店舗CD]"
        xSql = xSql & " AND [M_部門].[終了日付] >= ?"
        Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日付, varchar(10)
        xSql = xSql & " LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & " ON [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = 対象店舗.[企業CD]"
        xSql = xSql & " LEFT JOIN [M_単位] WITH(NOLOCK) "
        xSql = xSql & " ON [単位CD] = (CASE WHEN 店舗使用食材.配送部門CD = 0 THEN 店舗使用食材.発注単位 ELSE 店舗使用食材.本部発注単位 END)"
        xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK) "
        xSql = xSql & " ON [M_企業仕入先].[企業CD] = 店舗使用食材.企業CD"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = CASE WHEN 店舗使用食材.配送部門CD = 0 THEN 店舗使用食材.仕入先CD ELSE 0 END"
        xSql = xSql & " LEFT JOIN [M_店舗] AS 配送部門店舗 WITH(NOLOCK) "
        xSql = xSql & " ON 配送部門店舗.[企業CD] = 店舗使用食材.企業CD"
        xSql = xSql & " AND 配送部門店舗.[店舗CD] = 店舗使用食材.配送部門CD"
        xSql = xSql & " WHERE 中間ワーク.店舗別順位 = 1"
        If xIdx = 2 Then
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [WH_発注入力更新2014] AS WORK"
            xSql = xSql & " WHERE WORK.[SESSIONID] = 中間ワーク.[SESSIONID]"
            xSql = xSql & " AND WORK.[作成日時] = 中間ワーク.[作成日時]"
            xSql = xSql & " AND WORK.[企業CD] = 中間ワーク.[企業CD]"
            xSql = xSql & " AND WORK.[店舗CD] = 対象店舗.[店舗CD]"
            xSql = xSql & " AND WORK.[部門CD] = ISNULL([M_部門].[部門CD], 0)"
            xSql = xSql & " AND WORK.[仕入先CD] = CASE WHEN 店舗使用食材.配送部門CD = 0 THEN 店舗使用食材.仕入先CD ELSE 0 END"
            xSql = xSql & " AND WORK.[配送部門CD] = 店舗使用食材.配送部門CD"
            xSql = xSql & " AND WORK.[配送ﾊﾟﾀｰﾝCD] = 店舗使用食材.配送ﾊﾟﾀｰﾝCD"
            xSql = xSql & ")"
        End If
        '・業態名
        If InStr("," & apstrGyotai & ",", ",0,") = 0 Then
            xSql = xSql & " AND ? LIKE '%,' + CONVERT(varchar, [M_店舗].[業態CD]) + ',%'"
            Call xParameterList.AddVarchar("," & apstrGyotai & ",", Len(apstrGyotai)+2)
        End If
        '・地区名
        If InStr("," & apstrChiku & ",", ",0,") = 0 Then
            xSql = xSql & " AND ? LIKE '%,' + CONVERT(varchar, [M_店舗].[地区CD]) + ',%'"
            Call xParameterList.AddVarchar("," & apstrChiku & ",", Len(apstrChiku)+2)
        End If
        '・部門設定なし
        If apblnOnlyNoBumon Then
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [M_部門] AS 部門確認 WITH(NOLOCK)"
            xSql = xSql & " WHERE 部門確認.[企業CD] = [M_店舗].[企業CD]"
            xSql = xSql & " AND 部門確認.[店舗CD] = [M_店舗].[店舗CD]"
            xSql = xSql & " AND 部門確認.[終了日付] >= ?"
            Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日付, varchar(10)
            xSql = xSql & ")"
        Else
            '・部門コード
            Select Case aplngBumonCdShiteiMethod
            Case G_CON_SHITEI_METHOD_VALUE
                If apstrBumonCdFrom <> "" Then
                    xSql = xSql & " AND [M_部門].[部門CD] = ?"
                    Call xParameterList.AddNumeric(apstrBumonCdFrom, 4, 0) '部門CD, numeric(4,0)
                End If
            Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
                If apstrBumonCdFrom <> "" Then
                    xSql = xSql & " AND CONVERT(VARCHAR, [M_部門].[部門CD]) LIKE ?"
                    Call xParameterList.AddVarchar(apstrBumonCdFrom & "%", 5)
                End If
            Case G_CON_SHITEI_METHOD_RANGE
                If apstrBumonCdFrom <> "" Then
                    xSql = xSql & " AND [M_部門].[部門CD] >= ?"
                    Call xParameterList.AddNumeric(apstrBumonCdFrom, 4, 0) '部門CD, numeric(4,0)
                End If
                If apstrBumonCdTo <> "" Then
                    xSql = xSql & " AND [M_部門].[部門CD] <= ?"
                    Call xParameterList.AddNumeric(apstrBumonCdTo, 4, 0) '部門CD, numeric(4,0)
                End If
            Case G_CON_SHITEI_METHOD_MULTIPLE
                If apstrBumonCd <> "" Then
                    xSql = xSql & " AND ? LIKE '%,' + CONVERT(varchar, [M_部門].[部門CD]) + ',%'"
                    Call xParameterList.AddVarchar("," & apstrBumonCd & ",", Len(apstrBumonCd)+2)
                End If
            End Select
            '・部門名称
            If apstrBumonName <> "" Then
                xSql = xSql & " AND ([M_部門].[部門名称] LIKE ? OR [M_部門].[部門ｶﾅ名称] LIKE ?)"
                Call xParameterList.AddVarchar("%" & apstrBumonName & "%", 52)    '部門名称, varchar(50)
                Call xParameterList.AddVarchar("%" & apstrBumonName & "%", 52)    '部門ｶﾅ名称, varchar(50)
            End If
        End If
        '・オーダーブック
        If apblnWithoutNoOrderbook Then
            xSql = xSql & " AND (EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
            xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
            xSql = xSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
            xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [M_店舗].[企業CD]"
            xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [M_店舗].[店舗CD]"
            xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = ?"
            xSql = xSql & " AND [M_発注分類].[使用開始日] <= ?"
            xSql = xSql & " AND [M_発注分類].[使用終了日] >= ?"
            xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 1)"
            xSql = xSql & ")"
            xSql = xSql & " OR EXISTS "
            xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
            xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
            xSql = xSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
            xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [M_店舗].[企業CD]"
            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = [M_店舗].[業態CD]"
            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = ?"
            xSql = xSql & " AND [M_業態発注分類].[使用開始日] <= ?"
            xSql = xSql & " AND [M_業態発注分類].[使用終了日] >= ?"
            xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 1)"
            xSql = xSql & ")"
            xSql = xSql & ")"
            Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)      '企業食材CD, varchar(13)
            Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用開始日, varchar(10)
            Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用終了日, varchar(10)
            Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)      '企業食材CD, varchar(13)
            Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用開始日, varchar(10)
            Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '使用終了日, varchar(10)
        End If
        
        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkFromInterWork(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xObjArgument = Nothing
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear
    Next
    Set xObjArgument = Nothing
    Set xParameterList = Nothing
    
    afInsertWorkFromInterWork = True
    
End Function

Function afInsertWork_UPDATE()
'************************************************************************
'*  関数名      : Function afInsertWork_UPDATE
'*  機能概要    : [WH_発注入力更新2014]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 発注済み検索の場合、検索時発注量＝０のレコードも削除する
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_UPDATE = False
    
    Set xParameterList = New ParameterList
    'SQL文(指定日発注不可のレコードを削除する・[発注可フラグ]＝0は締時間超過なので表示対象)
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注入力更新2014] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [発注日] = ''"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_UPDATE(kensakuLoad_meisai.asp)")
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
    
    
    'SQL文(発注単価)
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] SET"
    xSql = xSql & " [発注単価] = [WH_発注入力更新2014].[入数] * [WH_発注入力更新2014].[単価]"
    xSql = xSql & " WHERE [WH_発注入力更新2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[企業CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '<企業CD, numeric(8,0),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_UPDATE(kensakuLoad_meisai.asp)")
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
    
    
    'SQL文(科目)
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] SET"
    xSql = xSql & " [科目CD] = TMP.科目CD"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WH_発注入力更新2014].[SESSIONID]"
    xSql = xSql & ",[WH_発注入力更新2014].[作成日時]"
    xSql = xSql & ",[WH_発注入力更新2014].[企業CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[部門CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[納品日]"
    xSql = xSql & ",[WH_発注入力更新2014].[指定科目CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[食材CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[配送部門CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",ISNULL(店舗中分類科目変換.変換後科目CD, ISNULL(店舗科目変換.変換後科目CD, ISNULL(中分類科目変換.変換後科目CD, ISNULL(基本科目変換.変換後科目CD, [M_大分類].科目CD)))) AS 科目CD"
    xSql = xSql & " FROM [WH_発注入力更新2014] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_大分類].[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND [M_大分類].[大分類CD] = [WH_発注入力更新2014].[大分類CD]"
    xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 基本科目変換 WITH(NOLOCK)"
    xSql = xSql & " ON 基本科目変換.[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND 基本科目変換.[店舗CD] = 0"
    xSql = xSql & " AND 基本科目変換.[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " AND 基本科目変換.[大分類CD] = [WH_発注入力更新2014].[大分類CD]"
    xSql = xSql & " AND 基本科目変換.[中分類CD] = 0"
    xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 中分類科目変換 WITH(NOLOCK)"
    xSql = xSql & " ON 中分類科目変換.[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND 中分類科目変換.[店舗CD] = 0"
    xSql = xSql & " AND 中分類科目変換.[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " AND 中分類科目変換.[大分類CD] = [WH_発注入力更新2014].[大分類CD]"
    xSql = xSql & " AND 中分類科目変換.[中分類CD] = [WH_発注入力更新2014].[中分類CD]"
    xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 店舗科目変換 WITH(NOLOCK)"
    xSql = xSql & " ON 店舗科目変換.[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND 店舗科目変換.[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND 店舗科目変換.[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " AND 店舗科目変換.[大分類CD] = [WH_発注入力更新2014].[大分類CD]"
    xSql = xSql & " AND 店舗科目変換.[中分類CD] = 0"
    xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 店舗中分類科目変換 WITH(NOLOCK)"
    xSql = xSql & " ON 店舗中分類科目変換.[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND 店舗中分類科目変換.[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND 店舗中分類科目変換.[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " AND 店舗中分類科目変換.[大分類CD] = [WH_発注入力更新2014].[大分類CD]"
    xSql = xSql & " AND 店舗中分類科目変換.[中分類CD] = [WH_発注入力更新2014].[中分類CD]"
    xSql = xSql & " WHERE [WH_発注入力更新2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[企業CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '<企業CD, numeric(8,0),>
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WH_発注入力更新2014].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WH_発注入力更新2014].[作成日時]"
    xSql = xSql & " AND TMP.[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND TMP.[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " AND TMP.[納品日] = [WH_発注入力更新2014].[納品日]"
    xSql = xSql & " AND TMP.[指定科目CD] = [WH_発注入力更新2014].[指定科目CD]"
    xSql = xSql & " AND TMP.[食材CD] = [WH_発注入力更新2014].[食材CD]"
    xSql = xSql & " AND TMP.[仕入先CD] = [WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & " AND TMP.[配送部門CD] = [WH_発注入力更新2014].[配送部門CD]"
    xSql = xSql & " AND TMP.[配送ﾊﾟﾀｰﾝCD] = [WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_UPDATE(kensakuLoad_meisai.asp)")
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
    
    
    'SQL文(検索時発注量 ＆ 摘要)
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] SET"
    xSql = xSql & " [ID] = ISNULL(CONVERT(varchar, [H_発注F].[ID]), 'NEW')"
    xSql = xSql & ",[検索時発注量] = ISNULL([H_発注F].[発注数量], 0)"
    xSql = xSql & ",[発注量] = ISNULL([H_発注F].[発注数量], 0)"
    xSql = xSql & ",[金額] = ROUND(ISNULL([H_発注F].[発注数量], 0) * [WH_発注入力更新2014].[入数] * [WH_発注入力更新2014].[単価] + 0.49, 0)"
    xSql = xSql & ",[摘要CD] = ISNULL([H_発注F].[摘要CD], 0)"
    xSql = xSql & ",[摘要文言] = ISNULL([H_発注F].[摘要文言], '')"
    xSql = xSql & " FROM [H_発注F]"
    xSql = xSql & " WHERE [WH_発注入力更新2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[企業CD] = ?"
    xSql = xSql & " AND [H_発注F].[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND [H_発注F].[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND [H_発注F].[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " AND [H_発注F].[仕入先CD] = [WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & " AND [H_発注F].[本部配送部門CD] = [WH_発注入力更新2014].[配送部門CD]"
    xSql = xSql & " AND [H_発注F].[納品日] = [WH_発注入力更新2014].[納品日]"
    xSql = xSql & " AND [H_発注F].[科目CD] = CASE WHEN [WH_発注入力更新2014].[科目CD] = [WH_発注入力更新2014].[指定科目CD] THEN 0 ELSE [WH_発注入力更新2014].[指定科目CD] END"
    xSql = xSql & " AND [H_発注F].[企業食材CD] = [WH_発注入力更新2014].[食材CD]"
    xSql = xSql & " AND [H_発注F].[発注締ﾌﾗｸﾞ] = 0"
    xSql = xSql & " AND [H_発注F].[配送ﾊﾟﾀｰﾝCD] = [WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '<企業CD, numeric(8,0),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_UPDATE(kensakuLoad_meisai.asp)")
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
    
    
    'SQL文(発注締済)
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] SET"
    xSql = xSql & " [発注締済量] = ISNULL(発注締済.発注数量, 0)"
    xSql = xSql & ",[締済金額] = ISNULL(発注締済.発注金額, 0)"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[本部配送部門CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[発注締ﾌﾗｸﾞ]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",SUM([発注数量]) AS 発注数量"
    xSql = xSql & ",SUM([発注金額]) AS 発注金額"
    xSql = xSql & " FROM [H_発注F]"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[本部配送部門CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[発注締ﾌﾗｸﾞ]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ") AS 発注締済"
    xSql = xSql & " WHERE [WH_発注入力更新2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[企業CD] = ?"
    xSql = xSql & " AND 発注締済.[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND 発注締済.[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND 発注締済.[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " AND 発注締済.[仕入先CD] = [WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & " AND 発注締済.[本部配送部門CD] = [WH_発注入力更新2014].[配送部門CD]"
    xSql = xSql & " AND 発注締済.[納品日] = [WH_発注入力更新2014].[納品日]"
    xSql = xSql & " AND 発注締済.[科目CD] = CASE WHEN [WH_発注入力更新2014].[科目CD] = [WH_発注入力更新2014].[指定科目CD] THEN 0 ELSE [WH_発注入力更新2014].[指定科目CD] END"
    xSql = xSql & " AND 発注締済.[企業食材CD] = [WH_発注入力更新2014].[食材CD]"
    xSql = xSql & " AND 発注締済.[発注締ﾌﾗｸﾞ] = 1"
    xSql = xSql & " AND 発注締済.[配送ﾊﾟﾀｰﾝCD] = [WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '<企業CD, numeric(8,0),>
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_UPDATE(kensakuLoad_meisai.asp)")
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
    
    
    If apstrKensakuType = "imgCmdOrderEnteredSearch" Then
        'SQL文(発注済み検索対象外レコードの削除)
        xSql = ""
        xSql = xSql & "DELETE FROM [WH_発注入力更新2014] "
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [企業CD] = ?"
        xSql = xSql & " AND [検索時発注量] = 0 "
        xSql = xSql & " AND [発注締済量] = 0 "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
        
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_UPDATE(kensakuLoad_meisai.asp)")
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
    End If
    Set xParameterList = Nothing
    
    afInsertWork_UPDATE = True
    
End Function


'***********************************************************************************************************************
'*-----  ワークテーブル作成ロジック群-ココマデ
'***********************************************************************************************************************


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xObjArgument
    Dim xDBResult
    Dim xIdx
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(食の安心情報ｻｰﾋﾞｽ使用区分を取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [食の安心情報ｻｰﾋﾞｽ使用区分]"
    xSql = xSql & " FROM [M_企業修正] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnUseSafetyFood = (cfTryCLng(xDBResult.FirstData, 0) = 1)
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_NONE:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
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
    
    'SQL文(食材情報を取得)
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 店舗使用食材.[企業食材CD]"      '0
    xSql = xSql & ",店舗使用食材.[企業食材名称]"    '1
    xSql = xSql & ",店舗使用食材.[規格]"            '2
    xSql = xSql & ",CASE WHEN 店舗使用食材.[配送部門CD] = 0 THEN 店舗使用食材.[発注入数] ELSE 店舗使用食材.[本部入数] END AS [発注入数]"        '3
    xSql = xSql & ",CASE WHEN 店舗使用食材.[配送部門CD] = 0 THEN 店舗使用食材.[発注単位] ELSE 店舗使用食材.[本部発注単位] END AS [発注単位]"    '4
    xSql = xSql & ",[M_単位].[単位名称] AS 発注単位名称"    '5
    xSql = xSql & ",店舗使用食材.[仕入先CD]"        '6
    xSql = xSql & ",店舗使用食材.[業者食材CD]"      '7
    xSql = xSql & ",店舗使用食材.[半製品区分]"      '8
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    xSql = xSql & " LEFT JOIN [M_単位] WITH(NOLOCK)"
    xSql = xSql & " ON [単位CD] = (CASE WHEN 店舗使用食材.[配送部門CD] = 0 THEN 店舗使用食材.[発注単位] ELSE 店舗使用食材.[本部発注単位] END)"
    xSql = xSql & " WHERE 店舗使用食材.[企業CD] = ?"
    xSql = xSql & " AND 店舗使用食材.[企業食材CD] = ?"
    xSql = xSql & " AND 店舗使用食材.[食材ID枝番] = 0" '1価のデータ取得
    xSql = xSql & " AND 店舗使用食材.[開始日] <= ?"
    xSql = xSql & " AND 店舗使用食材.[終了日] > ?"
    xSql = xSql & " AND 店舗使用食材.[取扱終了日] >= ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)  '企業食材CD, varchar(13)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '終了日, varchar(10)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '取扱終了日, varchar(10)
    Set xObjArgument = Nothing
    
    Set apShokuzaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apShokuzaiDBResult.Code
    Case SQL_SUCCESS
        If CLng(apShokuzaiDBResult.RecordTbl(8, 0)) = 1 Then
            apblnUseSafetyFood = False '半製品の場合、食の安心情報サービス使用しない
        End If
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_NONE:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If apShokuzaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(仕入先名称を取得)
    xSql = ""
    If aplngShiiresaki > 0 Then
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_企業仕入先].[仕入先略称]"
        xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_企業仕入先].[企業CD] = ?"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)   '仕入先CD, numeric(8,0)
    Else
        xSql = xSql & "SELECT"
        xSql = xSql & " '(配送)'+[店舗名称]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
        Call xParameterList.AddNumeric(aplngHaisou, 4, 0)       '店舗CD, numeric(4,0)
    End If
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrShiiresakiName = CStr(xDBResult.FirstData)
    Case SQL_DATA_NONE
        apstrShiiresakiName = ""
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
    
    'SQL文(合計金額を取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " SUM([発注量]) + SUM([発注締済量]) AS 発注量計"
    xSql = xSql & ",SUM([金額]) + SUM([締済金額]) AS 発注金額計"
    xSql = xSql & " FROM [WH_発注入力更新2014] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    
    Set apTotalDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apTotalDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTotalDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(発注単位・発注入数の表示要否を取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM [WH_発注入力更新2014] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND (ISNULL([発注単位], '') <> ? OR [入数] <> ?)"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    Call xParameterList.AddVarchar(apShokuzaiDBResult.RecordTbl(5, 0), 8)   '発注単位, varchar(8)
    Call xParameterList.AddMoney(apShokuzaiDBResult.RecordTbl(3, 0))        '入数, money
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnRequireHacchuTani = True
    Case SQL_DATA_NONE
        apblnRequireHacchuTani = False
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
    
    'SQL文(画面表示用データを取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ワーク.[店舗CD]"            '0
    xSql = xSql & ",[M_店舗].[店舗名称]"        '1
    xSql = xSql & ",ワーク.[部門CD] AS 部門CD"  '2
    xSql = xSql & ",NULLIF(ワーク.[部門CD], 0) AS 表示用部門CD" '3
    xSql = xSql & ",[M_部門].[部門名称]"        '4
    xSql = xSql & ",[M_店舗].[業態CD]"          '5
    xSql = xSql & ",[M_業態].[業態名称]"        '6
    xSql = xSql & ",[M_店舗].[地区CD]"          '7
    xSql = xSql & ",[M_地区].[地区名称]"        '8
    xSql = xSql & ",ワーク.[仕入先CD]"          '9
    xSql = xSql & ",ワーク.[配送部門CD]"        '10
    xSql = xSql & ",ワーク.[配送ﾊﾟﾀｰﾝCD]"       '11
    xSql = xSql & ",ワーク.[配送ﾊﾟﾀｰﾝ名称]"     '12
    xSql = xSql & ",ワーク.[発注単位]"          '13
    xSql = xSql & ",ワーク.[入数]"              '14
    xSql = xSql & ",ワーク.[業者食材CD]"        '15
    xSql = xSql & ",ワーク.[規格]"              '16
    xSql = xSql & ",ワーク.[発注量]"            '17
    xSql = xSql & ",ワーク.[発注締済量]"        '18
    xSql = xSql & ",ワーク.[発注単価]"          '19
    xSql = xSql & ",ワーク.[金額]"              '20
    xSql = xSql & ",ワーク.[締済金額]"          '21
    xSql = xSql & ",ワーク.[小数発注]"          '22
    xSql = xSql & ",ワーク.[更新ﾌﾗｸﾞ]"          '23
    xSql = xSql & ",ワーク.[発注可フラグ]"      '24
    xSql = xSql & ",ワーク.[検索時発注量]"      '25
    xSql = xSql & ",ワーク.[発注量制限数]"      '26
    xSql = xSql & ",ワーク.[指定科目CD]"        '27
    xSql = xSql & " FROM [WH_発注入力更新2014] AS ワーク WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = ワーク.[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ワーク.[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
    xSql = xSql & " ON [M_部門].[企業CD] = ワーク.[企業CD]"
    xSql = xSql & " AND [M_部門].[店舗CD] = ワーク.[店舗CD]"
    xSql = xSql & " AND [M_部門].[部門CD] = ワーク.[部門CD]"
    xSql = xSql & " LEFT JOIN [M_業態] WITH(NOLOCK)"
    xSql = xSql & " ON [M_業態].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_業態].[業態CD] = [M_店舗].[業態CD]"
    xSql = xSql & " LEFT JOIN [M_地区] WITH(NOLOCK)"
    xSql = xSql & " ON [M_地区].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_地区].[地区CD] = [M_店舗].[地区CD]"
    xSql = xSql & " WHERE ワーク.[SESSIONID] = ?"
    xSql = xSql & " AND ワーク.[作成日時] = ?"
    xSql = xSql & " AND ワーク.[企業CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    xSql = xSql & " ORDER BY"
    Select Case aplngSortOrder
    Case P_CON_SORT_ORDER_TENPO_CD
        xSql = xSql & " ワーク.[店舗CD]"
    Case P_CON_SORT_ORDER_GYOTAI_TENPO_CD
        xSql = xSql & " [M_店舗].[業態CD]"
        xSql = xSql & ",ワーク.[店舗CD]"
    Case P_CON_SORT_ORDER_CHIKU_TENPO_CD
        xSql = xSql & " [M_店舗].[地区CD]"
        xSql = xSql & ",ワーク.[店舗CD]"
    End Select
    xSql = xSql & ",ワーク.[部門CD]"
    xSql = xSql & ",ワーク.[配送ﾊﾟﾀｰﾝCD]"
    
    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)", aplngPageHoukou, aplngDisplayCount, aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '発注可能な店舗がありませんでした。
        aplngResultCode = P_CON_RESULT_CODE_NO_TENPO_HAISOU_PATTERN
        Exit Function
    Case SQL_DATA_DEL
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_DEL:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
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
    
    'SQL文(未更新存在フラグ（表示範囲外の分）を取得)
    apblnExistsNotUpdated = False
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ワーク.[更新ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [WH_発注入力更新2014] AS ワーク WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = ワーク.[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ワーク.[店舗CD]"
    xSql = xSql & " WHERE ワーク.[SESSIONID] = ?"
    xSql = xSql & " AND ワーク.[作成日時] = ?"
    xSql = xSql & " AND ワーク.[企業CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    xSql = xSql & " ORDER BY"
    Select Case aplngSortOrder
    Case P_CON_SORT_ORDER_TENPO_CD
        xSql = xSql & " ワーク.[店舗CD]"
    Case P_CON_SORT_ORDER_GYOTAI_TENPO_CD
        xSql = xSql & " [M_店舗].[業態CD]"
        xSql = xSql & ",ワーク.[店舗CD]"
    Case P_CON_SORT_ORDER_CHIKU_TENPO_CD
        xSql = xSql & " [M_店舗].[地区CD]"
        xSql = xSql & ",ワーク.[店舗CD]"
    End Select
    xSql = xSql & ",ワーク.[部門CD]"
    xSql = xSql & ",ワーク.[配送ﾊﾟﾀｰﾝCD]"
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xIdx = 0 To UBound(xDBResult.RecordTbl, 2)
            If xIdx < apMeisaiDBResult.RecordNumber Or xIdx >= apMeisaiDBResult.RecordNumber + aplngDisplayCount Then
                If cfTryCLng(xDBResult.RecordTbl(0, xIdx), 0) = 1 Then
                    apblnExistsNotUpdated = True
                    Exit For
                End If
            End If
        Next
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
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Const X_IDX_SHOKUZAI_CD             = 0 '企業食材CD
    Const X_IDX_SHOKUZAI_NAME           = 1 '企業食材名称
    Const X_IDX_SHOKUZAI_KIKAKU         = 2 '規格
    Const X_IDX_SHOKUZAI_IRISU          = 3 '発注入数
    Const X_IDX_SHOKUZAI_TANI_NAME      = 5 '発注単位名称
    Const X_IDX_SHOKUZAI_SHIIRESAKI_CD  = 6 '仕入先CD
    Const X_IDX_SHOKUZAI_GYOSHOKU_CD    = 7 '業者食材CD
    Const X_IDX_TOTAL_AMOUNT    = 0 '発注量計
    Const X_IDX_TOTAL_KINGAKU   = 1 '発注金額計
    Const X_IDX_GYOTAI_CODE = 5  '業態CD
    Const X_IDX_CHIKU_CODE  = 7  '地区CD
    Dim xCurrentPage        '現在ページ
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xBreakCd
    Dim xIdx
    
    ' 現在ページ
    xCurrentPage = apMeisaiDBResult.RecordNumber/aplngDisplayCount + 1
    ' 総ページ数
    xMaxPage = (apMeisaiDBResult.RecordCnt + aplngDisplayCount - 1) \ aplngDisplayCount
    ' ボタン表示制御
    If apMeisaiDBResult.DetailCode = BUTTON_BACK Or apMeisaiDBResult.DetailCode = BUTTON_BOTH Then
        xVisibleBtnPrev = "visible"
    Else
        xVisibleBtnPrev = "hidden"
    End If
    If apMeisaiDBResult.DetailCode = BUTTON_NEXT Or apMeisaiDBResult.DetailCode = BUTTON_BOTH Then
        xVisibleBtnNext = "visible"
    Else
        xVisibleBtnNext = "hidden"
    End If
%>
<div id="divMeisai_Head" style="padding: 5px;">
    <%'食材情報用のブロック'%>
    <table id="tblJyoken" style="margin-left: 120px; margin-bottom: 5px;">
    <tr>
        <td style="width:100px;"></td>
        <td style="width:100px;"></td>
        <td style="width:100px;"></td>
        <td style="width:100px;"></td>
        <td style="width:100px;"></td>
        <td style="width:100px;"></td>
    </tr>
    <tr>
        <th class="sub_cell_header cell_center">食材CD</td>
        <th class="sub_cell_header cell_center" colspan="3">食材名称</td>
        <th class="sub_cell_header cell_center">規格</td>
        <th class="sub_cell_header cell_center">納品日</td>
    </tr>
    <tr>
        <td class="cell_field cell_left">
            <% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_CD, 0)) %>
        </td>
        <td class="cell_field cell_left" colspan="3">
        <% If apblnUseSafetyFood Then %>
            <span class="forLinkText" id="idShokuzaiNameLink"><% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_NAME, 0)) %></span>
        <% Else %>
            <% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_NAME, 0)) %>
        <% End If %>
        </td>
        <td class="cell_field cell_left">
            <% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_KIKAKU, 0)) %>
        </td>
        <td class="cell_field cell_center">
            <% cwStr(apdateNouhinDate) %>
        </td>
    </tr>
    <tr>
        <th class="sub_cell_header cell_center" colspan="2">仕入先名称</td>
        <th class="sub_cell_header cell_center">発注単位</td>
        <th class="sub_cell_header cell_center">発注入数</td>
        <th class="sub_cell_header cell_center">発注/締済合計数量</td>
        <th class="sub_cell_header cell_center">発注/締済合計金額</td>
    </tr>
    <tr>
        <td class="cell_field cell_left" colspan="2">
            <% cwStr(apstrShiiresakiName) %>
        </td>
        <td class="cell_field cell_center">
            <% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_TANI_NAME, 0)) %>
        </td>
        <td class="cell_field cell_center">
            <% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_IRISU, 0)) %>
        </td>
        <td class="cell_field cell_right" id="idTotalHacchuAmount">
            <% cwStr(cfFormatCommaNumber(apTotalDBResult.RecordTbl(X_IDX_TOTAL_AMOUNT, 0), 0)) %>
        </td>
        <td class="cell_field cell_right" id="idTotalHacchuKingaku">
            <% cwStr(cfFormatCommaNumber(apTotalDBResult.RecordTbl(X_IDX_TOTAL_KINGAKU, 0), 0)) %>
        </td>
    </tr>
    </table>
    <%'ページ制御ボタン群'%>
    <table id="tblPageButtons" style="margin: 5px 0px;">
    <tr>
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
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, xCurrentPage)) %>><% cwStr(xIdx) %></option>
            <%  Next %>
            <% Else %>
                <option value="0" selected>0</option>
            <% End If %>
            </select>
            /<% cwStr(xMaxPage) %>ページ
        </td>
        <td width="60px" class="cell_left">
            （<% cwStr(apMeisaiDBResult.RecordCnt) %>件）
        </td>
        <td width="45px">
            <% If xVisibleBtnNext = "visible" Then 'Enter遷移用の細工' %>
            <a href="#" id="idPageNext_MeisaiSearch" onclick="asReDisplay_MeisaiSearch(this);">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む" />
            </a>
            <% Else %>
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
             onclick="asReDisplay_MeisaiSearch(this);" />
            <% End If %>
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
        <td width="280px" class="cell_right" style="padding-right: 10px">
            <span class="notUpdated">＊</span>マークは未更新を表しています。
        </td>
    </tr>
    </table>
</div>
<div id="divMeisai_TableHeader">
    <%
    '明細表のヘッダ行（位置固定）
    Call asCreateHtml_MeisaiSearch_TableHeader()
    %>
</div>
<div id="divMeisai_Main" class="clearfix" style="width:<% cwStr(cfIIf(apblnRequireHacchuTani, 1270, 1130)) %>px;">
    <table id="tblMeisai_Meisai" class="tbl_radius tbl_shadow tbl_border left" style="width:auto;">
    <%
    '明細表の明細行（スクロール）
    xBreakCd = -1
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        Select Case aplngSortOrder
        Case P_CON_SORT_ORDER_TENPO_CD
        Case P_CON_SORT_ORDER_GYOTAI_TENPO_CD
            If xBreakCd <> CLng(apMeisaiDBResult.RecordTbl(X_IDX_GYOTAI_CODE, xIdx)) Then
                Call asCreateHtml_MeisaiSearch_TableGyotai(xIdx)
            End If
            xBreakCd = CLng(apMeisaiDBResult.RecordTbl(X_IDX_GYOTAI_CODE, xIdx))
        Case P_CON_SORT_ORDER_CHIKU_TENPO_CD
            If xBreakCd <> CLng(apMeisaiDBResult.RecordTbl(X_IDX_CHIKU_CODE, xIdx)) Then
                Call asCreateHtml_MeisaiSearch_TableChiku(xIdx)
            End If
            xBreakCd = CLng(apMeisaiDBResult.RecordTbl(X_IDX_CHIKU_CODE, xIdx))
        End Select
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
    %>
    </table>
</div>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="strKensakuType"        value="<% cwStr(apstrKensakuType) %>" />
<input type="hidden" id="hidNouhinDate"         value="<% cwStr(apdateNouhinDate) %>" />
<input type="hidden" id="hidKamoku"             value="<% cwStr(aplngKamoku) %>" />
<input type="hidden" id="hidKigyoShokuzai"      value="<% cwStr(apstrKigyoShokuzai) %>" />
<input type="hidden" id="hidShiiresaki"         value="<% cwStr(aplngShiiresaki) %>" />
<input type="hidden" id="hidHaisou"             value="<% cwStr(aplngHaisou) %>" />
<input type="hidden" id="hidSortOrder"          value="<% cwStr(aplngSortOrder) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="lngRcdNumber"          value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="hidMaxRowIdx"          value="<% cwStr(UBound(apMeisaiDBResult.RecordTbl, 2)) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidShokuzaiCd"         value="<% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_CD, 0)) %>" />
<input type="hidden" id="hidShokuzaiName"       value="<% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_NAME, 0)) %>" />
<input type="hidden" id="hidShiiresakiCd"       value="<% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_SHIIRESAKI_CD, 0)) %>" />
<input type="hidden" id="hidGyoshaShokuzaiCd"   value="<% cwStr(apShokuzaiDBResult.RecordTbl(X_IDX_SHOKUZAI_GYOSHOKU_CD, 0)) %>" />
<input type="hidden" id="hidExistsNotUpdated"   value="<% cwStr(apblnExistsNotUpdated) %>" />
<textarea id="idJsonArea_Meisai" class="nodisp">
<%  Call asCreateJSON_MeisaiSearch() %>
</textarea>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
<table id="tblMeisai_Header" class="tbl_radius tbl_shadow tbl_border left" style="width:100%;">
<tr>
    <td class="cell_header cell_center meisai_TenpoCode">
        店舗CD
    </td>
    <td class="cell_header cell_center meisai_TenpoName">
        店舗名称
    </td>
    <td class="cell_header cell_center meisai_BumonCode">
        部門CD
    </td>
    <td class="cell_header cell_center meisai_BumonName">
        部門名称
    </td>
    <td class="cell_header cell_center meisai_HaisouPattern">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'divKomokuHaisouPattern')">
            配送パターン
        </span>
    </td>
    <td class="cell_header cell_center meisai_HacchuAmount">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'divKomokuHacchuRyou')">
            発注量
        </span>
    </td>
    <% If apblnRequireHacchuTani Then %>
    <td class="cell_header cell_center meisai_HacchuTani">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'divKomokuHacchuTani')">
            発注単位
        </span>
    </td>
    <td class="cell_header cell_center meisai_HacchuIrisu">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'divKomokuNyuusuu')">
            発注入数
        </span>
    </td>
    <% End If %>
    <td class="cell_header cell_center meisai_Kikaku">
        規格
    </td>
    <td class="cell_header cell_center meisai_ShimeZumiAmount">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'divKomokuHacchuSimeSumi')">
            発注締済量
        </span>
    </td>
    <td class="cell_header cell_center meisai_HacchuTanka">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'divKomokuHacchuTanka')">
            発注単価
        </span>
    </td>
    <td class="cell_header cell_center meisai_Kingaku">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'divKomokuMoney')">
            金額
        </span>
    </td>
</tr>
</table>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableGyotai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableGyotai()
'*  機能概要    : 検索処理結果の業態ヘッダHTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Const X_IDX_GYOTAI_CODE = 5  '業態CD
    Const X_IDX_GYOTAI_NAME = 6  '業態名称
%>
<tr>
    <td class="cell_header2" colspan="<% cwStr(cfIIf(apblnRequireHacchuTani, 12, 10)) %>">
        業態CD：<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_GYOTAI_CODE, vIdx)) %>　
        業態名：<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_GYOTAI_NAME, vIdx)) %>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableChiku(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableChiku()
'*  機能概要    : 検索処理結果の地区ヘッダHTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Const X_IDX_CHIKU_CODE  = 7  '地区CD
    Const X_IDX_CHIKU_NAME  = 8  '地区名称
%>
<tr>
    <td class="cell_header2" colspan="<% cwStr(cfIIf(apblnRequireHacchuTani, 12, 10)) %>">
        地区CD：<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_CHIKU_CODE, vIdx)) %>　
        地区名：<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_CHIKU_NAME, vIdx)) %>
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Const X_IDX_TENPO_CD            = 0  '店舗CD
    Const X_IDX_TENPO_NAME          = 1  '店舗名称
    Const X_IDX_BUMON_CD            = 2  '部門CD
    Const X_IDX_BUMON_CD_FOR_TEXT   = 3  '表示用部門CD
    Const X_IDX_BUMON_NAME          = 4  '部門名称
    Const X_IDX_SHIIRESAKI_CD       = 9  '仕入先CD
    Const X_IDX_HAISOU_BUMON_CD     = 10 '配送部門CD
    Const X_IDX_HAISOU_PATTERN_CD   = 11 '配送ﾊﾟﾀｰﾝCD
    Const X_IDX_HAISOU_PATTERN_NAME = 12 '配送ﾊﾟﾀｰﾝ名称
    Const X_IDX_HACCHU_TANI         = 13 '発注単位
    Const X_IDX_HACCHU_IRISU        = 14 '入数
    Const X_IDX_KIKAKU              = 16 '規格
    Const X_IDX_HACCHU_AMOUNT       = 17 '発注量
    Const X_IDX_SHIME_ZUMI_AMOUNT   = 18 '発注締済量
    Const X_IDX_HACCHU_TANKA        = 19 '発注単価
    Const X_IDX_KINGAKU             = 20 '金額
    Const X_IDX_SHIMEZUMI_KINGAKU   = 21 '締済金額
    Const X_IDX_DECIMAL_HACCHU      = 22 '小数発注
    Const X_IDX_UPDATE_FLAG         = 23 '更新フラグ
    Const X_IDX_ENABLE_HACCHU       = 24 '発注可フラグ
    Const X_IDX_DEFAULT_AMOUNT      = 25 '検索時発注量
    Const X_IDX_KAMOKU_CD           = 27 '指定科目CD
    Dim xCellFieldClass
    Dim xVisibilityOfNotUpdated
    Dim xTextValue
    xCellFieldClass = cfIIf(vIdx Mod 2 = 0, "cell_field", "cell_field_odd")
    xVisibilityOfNotUpdated = cfIIf(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_UPDATE_FLAG, vIdx), 0) = 1, "visible", "hidden")
    xTextValue = cfIif(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, vIdx), 0) = 0, "", apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, vIdx))
%>
<tr>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_TenpoCode">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TENPO_CD, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_TenpoName">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TENPO_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_BumonCode">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_BUMON_CD_FOR_TEXT, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_BumonName">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_BUMON_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_HaisouPattern">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_HAISOU_PATTERN_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_HacchuAmount">
        <% If CStr(apMeisaiDBResult.RecordTbl(X_IDX_ENABLE_HACCHU, vIdx)) = "True" Then %>
        <span class="notUpdated" id="idNotUpdated_<% cwStr(vIdx) %>" style="visibility:<% cwStr(xVisibilityOfNotUpdated) %>">＊</span>
        <input type="text" id="curHacchuAmount_<% cwStr(vIdx) %>" class="txtNum8 curHacchuAmount"
         maxlength="<% cwStr(cfIIf(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_DECIMAL_HACCHU, vIdx), 0) = 1, 9, 7)) %>"
         value="<% cwStr(xTextValue) %>" />
        <% Else %>
        <%  cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, vIdx), 0)) %>
        <input type="hidden" id="curHacchuAmount_<% cwStr(vIdx) %>" value="<% cwStr(xTextValue) %>" />
        <% End If %>
        <%'店舗CD、部門CD、仕入先CD、配送部門CD、配送ﾊﾟﾀｰﾝCD'%>
        <input type="hidden" id="lngTenpoCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TENPO_CD, vIdx)) %>" />
        <input type="hidden" id="lngBumonCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_BUMON_CD, vIdx)) %>" />
        <input type="hidden" id="lngKamokuCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_KAMOKU_CD, vIdx)) %>" />
        <input type="hidden" id="lngShiiresakiCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_SHIIRESAKI_CD, vIdx)) %>" />
        <input type="hidden" id="lngHaisouBumonCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_HAISOU_BUMON_CD, vIdx)) %>" />
        <input type="hidden" id="lngHaisouPatternCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_HAISOU_PATTERN_CD, vIdx)) %>" />
    </td>
    <% If apblnRequireHacchuTani Then %>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_HacchuTani">
        <span class="different"><% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_TANI, vIdx)) %></span>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_HacchuIrisu">
        <span class="different"><% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_IRISU, vIdx)) %></span>
    </td>
    <% End If %>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_Kikaku" id="lngKikaku_<% cwStr(vIdx) %>">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_KIKAKU, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_ShimeZumiAmount">
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(X_IDX_SHIME_ZUMI_AMOUNT, vIdx), 0)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_HacchuTanka">
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_TANKA, vIdx), 2)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_Kingaku" id="idKingaku_<% cwStr(vIdx) %>">
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(X_IDX_KINGAKU, vIdx)+apMeisaiDBResult.RecordTbl(X_IDX_SHIMEZUMI_KINGAKU, vIdx), 0)) %>
    </td>
</tr>
<%
End Sub


Sub asCreateJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiSearch()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Const X_IDX_TOTAL_AMOUNT    = 0 '発注量計
    Const X_IDX_TOTAL_KINGAKU   = 1 '発注金額計
    Const X_IDX_HACCHU_IRISU        = 14 '入数
    Const X_IDX_HACCHU_AMOUNT       = 17 '発注量
    Const X_IDX_SHIMEZUMI_AMOUNT    = 18 '発注締済量
    Const X_IDX_HACCHU_TANKA        = 19 '発注単価
    Const X_IDX_KINGAKU             = 20 '金額
    Const X_IDX_SHIMEZUMI_KINGAKU   = 21 '締済金額
    Const X_IDX_DECIMAL_HACCHU      = 22 '小数発注
    Const X_IDX_DEFAULT_AMOUNT      = 25 '検索時発注量
    Const X_IDX_HACCHU_LIMIT_AMOUNT = 26 '発注量制限数
    Dim xHidden_TotalAmount
    Dim xHidden_TotalKingaku
    Dim xIdx
    Response.Write "{" & afWrapStr("lngMaxRowIdx")  & ":" & afWrapVal(UBound(apMeisaiDBResult.RecordTbl, 2))
    Response.Write "," & afWrapStr("arrRecords")    & ":"
    Response.Write "["
    xHidden_TotalAmount = cfTryCCur(apTotalDBResult.RecordTbl(X_IDX_TOTAL_AMOUNT, 0), 0)
    xHidden_TotalKingaku = cfTryCLng(apTotalDBResult.RecordTbl(X_IDX_TOTAL_KINGAKU, 0), 0)
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        If xIdx > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("HacchuAmount")  & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("HacchuIrisu")   & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_IRISU, xIdx), 0))
        Response.Write "," & afWrapStr("HacchuTanka")   & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_TANKA, xIdx), 0))
        Response.Write "," & afWrapStr("Kingaku")       & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_KINGAKU, xIdx), 0))
        Response.Write "," & afWrapStr("ShimezumiAmount")  & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_SHIMEZUMI_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("ShimezumiKingaku")  & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_SHIMEZUMI_KINGAKU, xIdx), 0))
        Response.Write "," & afWrapStr("DecimalHacchu") & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_DECIMAL_HACCHU, xIdx), 0))
        Response.Write "," & afWrapStr("DefaultAmount") & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_DEFAULT_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("LimitAmount")   & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_LIMIT_AMOUNT, xIdx), 0))
        Response.Write "}"
        xHidden_TotalAmount = xHidden_TotalAmount - cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, xIdx), 0) - cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_SHIMEZUMI_AMOUNT, xIdx), 0)
        xHidden_TotalKingaku = xHidden_TotalKingaku - cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_KINGAKU, xIdx), 0) - cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_SHIMEZUMI_KINGAKU, xIdx), 0)
    Next
    Response.Write "]"
    Response.Write "," & afWrapStr("Hidden_TotalAmount")    & ":" & afWrapVal(xHidden_TotalAmount)
    Response.Write "," & afWrapStr("Hidden_TotalKingaku")   & ":" & afWrapVal(xHidden_TotalKingaku)
    Response.Write "}"
End Sub

Function afWrapStr(ByVal vStr)
    afWrapStr = """" & vStr & """"
End Function
Function afWrapVal(ByVal vStr)
    afWrapVal = vStr
End Function


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
