<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf420/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->  <%'発注入力関連の共通関数%>
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 16.7.20  配送設定(臨時)の設定が効かない場合がある不具合を修正 by 田坂
'*              : Rev 16.7.26  表示区分 = 2(入荷数)の集計誤りを修正 by 吉村
'*              : Rev 16.8.8   臨時の追加配送設定で締時間を過ぎても入力できる不具合を修正 by 高木
'*              : Rev 16.8.25  締済みの発注データが表示されてしまうバグ修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水、土井
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Class clsDeliverySetting    '配送設定情報クラス
    Public SupplierCode                 '仕入先CD
    Public StoreCode                    '店舗CD
    Public DeliveryPatternCode          '配送パターンCD
    Public DeliveryPossibleDivision(27) '納品可否区分(-1:使用不可、0:納品不可、1～7:発注曜日)

    'コンストラクタ
    Private Sub Class_Initialize()
        Dim xIdx
        '納品可否区分を納品不可で初期化
        For xIdx = 0 To 27
            DeliveryPossibleDivision(xIdx) = 0
        Next
    End Sub
End Class
    Dim apObjArrayDeliverySetting()  '配送設定情報配列
    Dim apObjVbs_Order               '配送設定(共通処理)
   
    Call csMonitorLog("kensakuLoad_meisai.asp", "START")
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
    agstrLogName                        = apRequestDataMap.GetStr("strLogName")
    aplngDisplayCount                   = apRequestDataMap.GetInt("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)                                           '表示件数
    apdateOrderingAssumedDate           = apRequestDataMap.GetStr("dateOrderingAssumedDate")                                                            '発注想定日
    apdateDisplayPeriodCoveredFrom      = apRequestDataMap.GetStr("dateDisplayPeriodCoveredFrom")                                                       '表示対象期間(From)
    apdateDisplayPeriodCoveredTo        = apRequestDataMap.GetStr("hidDisplayPeriodCoveredTo")                                                          '表示対象期間(To)
    apdateReferenceDate                 = apRequestDataMap.GetStr("dateReferenceDate")                                                                  '基準日
    aplngInputMethod                    = apRequestDataMap.GetInt("lngInputMethod", P_CON_INPUT_METHOD_LOGISTICS_CENTER)                                '入力方法
    apstrLogisticsCenterValue           = apRequestDataMap.GetStr("lngButsuryuCenter_thf420")                                                           '物流センター(Value)
    apstrLogisticsCenterText            = apRequestDataMap.GetStr("lngButsuryuCenter_thf420_text")                                                      '物流センター(Text)
    apstrHandlingCommodityGroupValue    = apRequestDataMap.GetStr("lngToriatsukaiShohinGroup_thf420")                                                   '取扱商品グループ(Value)
    apstrOrderClassificationValue       = apRequestDataMap.GetStr("lngHacchuBunrui_thf420")                                                             '発注分類(Value)
    apstrSupplierValue                  = apRequestDataMap.GetStr("lngShiiresaki_thf420")                                                               '仕入先(Value)
    apstrDeliveryPatternValue           = Right(apRequestDataMap.GetStr("lngHaisou_pattern_thf420"),4)                                                  '配送パターン(Value)
    apstrLargeClassificationValue       = apRequestDataMap.GetStr("lngShokuzaiDaiBunrui")                                                               '大分類(Value)
    apstrIngredientsCodeFrom            = apRequestDataMap.GetStr("strIngredientsCodeFrom")                                                             '食材コードFrom
    apstrIngredientsCodeTo              = apRequestDataMap.GetStr("strIngredientsCodeTo")                                                               '食材コードTo
    apstrIngredientsCode                = apRequestDataMap.GetStr("strIngredientsCode")                                                                 '食材コード(複数指定)
    aplngIngredientsCodeMethod          = apRequestDataMap.GetInt("lngIngredientsCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)                          '食材コード指定方法
    apstrIngredientsName                = apRequestDataMap.GetStr("strIngredientsName")                                                                 '食材名
    aplngRefiner                        = apRequestDataMap.GetInt("lngRefiner", P_CON_REFINER_NOT_SPECIFIED)                                            '絞込み条件
    aplngDisplayOrder                   = apRequestDataMap.GetInt("lngDisplayOrder", P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode)  '表示順
    aplngOrderEnteredSearchFlg          = apRequestDataMap.GetInt("lngOrderEnteredSearchFlg",0)                                                         '発注入力済検索フラグ(0：検索実行、1：発注入力済検索)

    apstrWorkCreateDate                 = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())            'ワーク作成日時
    aplngCurrentPage                    = apRequestDataMap.GetInt("lngCurrentPage", 1)
    apstrSourceId                       = apRequestDataMap.GetStr("strSourceId")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        '検索実行時(ページ遷移以外)の場合
        If aplngOrderEnteredSearchFlg Then
            '発注入力済検索フラグ=1の場合
            Call csCollectOperationLog("発注入力済検索")
        Else
            '発注入力済検索フラグ=0の場合
            Call csCollectOperationLog("検索実行")
        End If

	    'アクションログ出力(検索開始)
        Call asPutUserActionLog_Search_Start(aplngOrderEnteredSearchFlg _
                                            ,aplngDisplayCount _
                                            ,apdateOrderingAssumedDate _
                                            ,apdateDisplayPeriodCoveredFrom _
                                            ,apdateDisplayPeriodCoveredTo _
                                            ,apstrLogisticsCenterValue _
                                            ,apstrOrderClassificationValue _
                                            ,apstrHandlingCommodityGroupValue _
                                            ,apstrSupplierValue _
                                            ,apstrDeliveryPatternValue _
                                            ,apstrLargeClassificationValue _
                                            ,aplngIngredientsCodeMethod _
                                            ,apstrIngredientsCodeFrom _
                                            ,apstrIngredientsCodeTo _
                                            ,apstrIngredientsCode _
                                            ,apstrIngredientsName _
                                            ,aplngRefiner _
                                            ,aplngDisplayOrder _
                                            )
    End If

    '表示対象期間の日数
    apDisplayPeriodCoveredDayCount = DateDiff("d", apdateDisplayPeriodCoveredFrom, apdateDisplayPeriodCoveredTo)

    '入力対象期間(発注想定日の翌日～表示対象期間To)の日数
    apInputPeriodCoveredDayCount = DateDiff("d", DateAdd("d",1,apdateOrderingAssumedDate), apdateDisplayPeriodCoveredTo)
    '入力対象期間From(発注想定日の翌日)のインデックス
    apInputPeriodCoveredFromIdx = DateDiff("d", apdateDisplayPeriodCoveredFrom,DateAdd("d",1,apdateOrderingAssumedDate))

    'サーバー名を取得
    apServerName = cfGetServerName()

    '入力方法が食材単位の場合の選択物流センター配列と全ての物流センターを含むかどうかをセット
    Dim xTmpShiiresakiCdButsuryuCenterCd
    If Not afIsInputMethod_LogisticsCenter() Then
        '入力方法が食材単位の場合
        '選択された物流センターを配列に分解
        apStrArrShiiresakiCdButsuryuCenterCd = Split(apstrLogisticsCenterValue,",")

        '選択された物流センターに"全ての物流センター"を含むかを判断
        apIsIncludeLogisticsCenterNoSelect = False
        For Each xTmpShiiresakiCdButsuryuCenterCd In apStrArrShiiresakiCdButsuryuCenterCd
            If xTmpShiiresakiCdButsuryuCenterCd = 0 Then
                apIsIncludeLogisticsCenterNoSelect = True
                Exit For
            End If
        Next
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrSourceId = "" Then
            '検索実行時(ページ遷移以外)の場合
            '操作監視履歴(検索開始)
            Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        End If

        'メイン処理呼び出し
        Call asAjaxMain()
        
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

    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL,G_CON_RESULT_CODE_NO_DATA
        '操作監視履歴(検索終了)
        Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
    End Select

    'DB接続解除
    Call cfCloseDatabase

    Set apRequestDataMap = Nothing
    
    If apstrSourceId = "" Then
        '検索実行時(ページ遷移以外)の場合
	    'アクションログ出力(検索終了)
        Call asPutUserActionLog_Search_End(aplngDataCount)
    End If

    Call csMonitorLog("kensakuLoad_meisai.asp", "END" & vbCrLf)
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "asAjaxMain")
    
    '--------------------------------------------------------
    '発注想定日チェック
    '--------------------------------------------------------
    If Not afCheckOrderingAssumedDate Then
        Exit Sub
    End If

    If apstrSourceId = "" Then
        '検索ボタン押下時
        '--------------------------------------------------------
        ' 複数部門チェック
        '--------------------------------------------------------
        '表示対象となる店舗データで、部門の登録が複数となる店舗が存在する場合、入力不可（エラーメッセージ表示）
        If Not afCheckDepartmentCountNotMultiple() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 企業CD切替情報を取得
        '--------------------------------------------------------
        If Not afSelectNewAndOldKigyoCd() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        'ワークデータ作成
        '--------------------------------------------------------
        If Not afCreateWorkData() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And apMeisaiDBResult.RecordCnt = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 曜日背景色用データを取得
    '--------------------------------------------------------
    If Not afGetWeekDayColorList() Then
        Exit Sub
    End If
    
End Sub

'************************************************************************
'*  関数名      : afCheckOrderingAssumedDate
'*  機能概要    : 発注想定日チェック
'*  引数        : なし
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Function afCheckOrderingAssumedDate()
    Call csMonitorLog("kensakuLoad_meisai.asp", "afCheckOrderingAssumedDate")
    Dim xObjOrder_cpt
    Dim xdateOrderingAssumedDate

    afCheckOrderingAssumedDate = False

    Set xObjOrder_cpt = New vbs_order_cpt
    Call xObjOrder_cpt.SetRequiredItem(agstrLogName,agblnDebugMode)
    xdateOrderingAssumedDate = xObjOrder_cpt.cfGetHatchuSoteibi()
    Set xObjOrder_cpt = Nothing

    If xdateOrderingAssumedDate = "" Then
        '戻り値が空の場合は異常終了
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If

    If apdateOrderingAssumedDate < xdateOrderingAssumedDate Then
        '発注想定日＠検索条件 < 現在日付 の場合、エラーメッセージを表示
        aplngResultCode = P_CON_RESULT_CODE_ORDERINGASSUMEDDATE_CHECKERROR
        Exit Function
    End If

    afCheckOrderingAssumedDate = True
End Function

Function afCheckDepartmentCountNotMultiple()
'************************************************************************
'*  関数名      : Function afCheckDepartmentCountNotMultiple
'*  機能概要    : 複数部門チェック
'*  引数        : 無し
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afCheckDepartmentCountNotMultiple")
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    '本部ログイン時用変数
    Dim xIdx

    afCheckDepartmentCountNotMultiple = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    TOP 1 COUNT(*) AS 部門件数  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_部門 WITH (NOLOCK)  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_部門.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                        FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                       UNION "
    xSql = xSql & "                      SELECT DISTINCT 新企業CD "
    xSql = xSql & "                        FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                     ) "
    If apblnIsTenpo Then
        '店舗ログインの場合
        xSql = xSql & "    AND M_部門.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0) '店舗CD
    Else
        '本部ログインの場合
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "            *  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            M_物流ｾﾝﾀｰ営業所店舗関連  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = M_部門.企業CD "
        xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD = M_部門.店舗CD "
        If afIsInputMethod_LogisticsCenter() Then
            '入力方法 = 物流センター単位 の場合
            xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
            xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? "
            Call xParameterList.AddNumeric(Right(apstrLogisticsCenterValue,4), 4, 0)    '物流ｾﾝﾀｰCD
            Call xParameterList.AddNumeric(Left(apstrLogisticsCenterValue,8), 8, 0)     '仕入先CD
        Else
            '入力方法 = 食材単位 の場合
            If Not apIsIncludeLogisticsCenterNoSelect Then
                '選択した物流センターに"全ての物流センター"を含まない場合、選択された物流センターをWhere句に追加
                xSql = xSql & "            AND ("
                For xIdx = 0 To Ubound(apStrArrShiiresakiCdButsuryuCenterCd)
                    If xIdx Then
                        xSql = xSql & " OR "
                    End If
                    xSql = xSql & "               (M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
                    xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? ) "
                    Call xParameterList.AddNumeric(Right(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),4), 4, 0)    '物流ｾﾝﾀｰCD
                    Call xParameterList.AddNumeric(Left(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),8), 8, 0)     '仕入先CD
                Next
                xSql = xSql & "            ) "
            End If
        End If
        xSql = xSql & "    )  "
    End If
    xSql = xSql & "    AND M_部門.終了日付 >= ? "
    Call xParameterList.AddVarchar(apdateOrderingAssumedDate,10)            '発注想定日
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    M_部門.企業CD "
    xSql = xSql & "    , M_部門.店舗CD  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    部門件数 DESC "
    
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afCheckDepartmentCountNotMultiple:1",xSql,xParameterList)
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckDepartmentCountNotMultiple(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) > 1 Then
            aplngResultCode = P_CON_RESULT_CODE_DEPARTMENTCOUNTNOTMULTIPLE_CHECKERROR
            Exit Function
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
    Set xParameterList = Nothing
    
    afCheckDepartmentCountNotMultiple = True
    
End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afDeleteWork_MeisaiSearch")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_物流センター用発注入力] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名
    
    'DELETE実行
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afDeleteWork_MeisaiSearch",xSql,xParameterList)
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

Function afSelectNewAndOldKigyoCd()
'************************************************************************
'*  関数名      : Function afSelectNewAndOldKigyoCd
'*  機能概要    : 旧企業CDの取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afSelectNewAndOldKigyoCd")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    afSelectNewAndOldKigyoCd = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [旧企業CD] "
    xSql = xSql & "  FROM [MNT_物流ｾﾝﾀｰ利用企業CD切替] WITH(NOLOCK) "
    xSql = xSql & " WHERE [新企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)        'ログオン企業CD
    
    'SQL実行
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afSelectNewAndOldKigyoCd",xSql,xParameterList)
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectNewAndOldKigyoCd(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngOldKigyoCd = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
        aplngOldKigyoCd = 0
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
    
    afSelectNewAndOldKigyoCd = True
    
End Function

'************************************************************************
'*  関数名      : afCreateWorkData
'*  機能概要    : ワークデータ作成
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Function afCreateWorkData()
    Call csMonitorLog("kensakuLoad_meisai.asp", "afCreateWorkData")
    Dim xReturn
    xReturn = False

    '--------------------------------------------------------
    '食材データ取得
    '--------------------------------------------------------
    If Not afGetShokuzaiData() Then
        Exit Function
    End If

    '--------------------------------------------------------
    '配送データ取得
    '--------------------------------------------------------
    If Not afGetDeliveryData() Then
        Exit Function
    End If

    '--------------------------------------------------------
    'ワークテーブル登録
    '--------------------------------------------------------
    If Not afInsertWork_MeisaiSearch() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 食材設定チェック
    '--------------------------------------------------------
    '検索結果データに「店舗：食材＝1：1とならない食材データ」が存在する場合、入力不可（エラーメッセージ表示）
    If Not afCheckIngredientsSetting() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    '発注データ更新
    '--------------------------------------------------------
    If Not afUpdateWork_OrderData() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    '在庫データ登録
    '--------------------------------------------------------
    If Not afInsertWork_InventoryData() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    '在庫情報更新
    '--------------------------------------------------------
    If Not afUpdateWork_InventoryData() Then
        Exit Function
    End If
    
    xReturn = True

    afCreateWorkData = xReturn
End Function

'************************************************************************
'*  関数名      : afGetShokuzaiData
'*  機能概要    : 食材データ取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 16.8.25  締済みの発注データが表示されてしまうバグ修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Function afGetShokuzaiData()
    Call csMonitorLog("kensakuLoad_meisai.asp", "afGetShokuzaiData")
    Dim xReturn
    Dim xParameterList
    Dim xSql
    Dim xSql_TempTable
    Dim xIdx
    Dim xArray
    Dim xAverageShipmentCountSql                '平均出荷数Sql
    Dim xAverageShipmentCountDayCount           '平均出荷数対象日数
    Dim xAverageShipmentCountSql_JoinThisMonth  '平均出荷数Join項目Sql(当月)
    Dim xAverageShipmentCountSql_JoinLastMonth  '平均出荷数Join項目Sql(前月)
    Dim xOrderRecommendationSql                 '発注勧告Sql
    Dim xOrderRecommendationConditionSql        '発注勧告条件Sql

    xReturn = False

    Set xParameterList = New ParameterList

    '食材共通関数用
    Dim xObjArgument
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_HaisoPatternCd = True
    xObjArgument.Select_BaikaItem = True
    xObjArgument.DisableAddedDelivery = True

    '平均出荷数用SQLを生成
    If afIsEndOfTheMonth(apdateReferenceDate) Then
        '基準日が月末の場合
        For xIdx = 1 To cfGetDaysInMonth(apdateReferenceDate)
            If xIdx <> 1 Then
                xAverageShipmentCountSql = xAverageShipmentCountSql & "+"
            End If
            xAverageShipmentCountSql = xAverageShipmentCountSql & "ISNULL(TEMP_平均出荷数_当月.数量" & cfZeroFmt(xIdx,2) & ",0)"
            xAverageShipmentCountDayCount = xAverageShipmentCountDayCount + 1
            xAverageShipmentCountSql_JoinThisMonth = xAverageShipmentCountSql_JoinThisMonth & ", SUM(ISNULL(数量" & cfZeroFmt(xIdx,2) & ", 0)) 数量" & cfZeroFmt(xIdx,2) & ""
        Next
    Else
        '基準日が月末でない場合
        For xIdx = 1 To CLng(cfDay(apdateReferenceDate))
            If xIdx <> 1 Then
                xAverageShipmentCountSql = xAverageShipmentCountSql & "+"
            End If
            xAverageShipmentCountSql = xAverageShipmentCountSql & "ISNULL(TEMP_平均出荷数_当月.数量" & cfZeroFmt(xIdx,2) & ",0)"
            xAverageShipmentCountDayCount = xAverageShipmentCountDayCount + 1
            xAverageShipmentCountSql_JoinThisMonth = xAverageShipmentCountSql_JoinThisMonth & ", SUM(ISNULL(数量" & cfZeroFmt(xIdx,2) & ", 0)) 数量" & cfZeroFmt(xIdx,2) & ""
        Next
        For xIdx = CLng(cfDay(DateAdd("d",1,DateAdd("m",-1,apdateReferenceDate)))) To cfGetDaysInMonth(DateAdd("m",-1,apdateReferenceDate))
            xAverageShipmentCountSql = xAverageShipmentCountSql & "+ISNULL(TEMP_平均出荷数_前月.数量" & cfZeroFmt(xIdx,2) & ",0)"
            xAverageShipmentCountDayCount = xAverageShipmentCountDayCount + 1
            xAverageShipmentCountSql_JoinLastMonth = xAverageShipmentCountSql_JoinLastMonth & ", SUM(ISNULL(数量" & cfZeroFmt(xIdx,2) & ", 0)) 数量" & cfZeroFmt(xIdx,2) & ""
        Next
    End If
    xAverageShipmentCountSql = "-(" & xAverageShipmentCountSql & ")/" & xAverageShipmentCountDayCount
    xAverageShipmentCountSql = "CEILING(" & xAverageShipmentCountSql & ")" '整数に切り上げ

    '一時テーブルを作成するSQL(レスポンス改善の為にメインとなるテーブルを先に絞り込んで一時テーブルとする)
    xSql_TempTable = ""
    xSql_TempTable = xSql_TempTable & "SELECT "
    xSql_TempTable = xSql_TempTable & "      *  "
    xSql_TempTable = xSql_TempTable & "INTO #TEMP_THF420_SHOKUZAIDATA  "
    xSql_TempTable = xSql_TempTable & "FROM "
    xSql_TempTable = xSql_TempTable & "    M_物流ｾﾝﾀｰ取扱商品 WITH(NOLOCK) "
    xSql_TempTable = xSql_TempTable & "WHERE "
    xSql_TempTable = xSql_TempTable & "    M_物流ｾﾝﾀｰ取扱商品.企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    xSql_TempTable = xSql_TempTable & "    AND M_物流ｾﾝﾀｰ取扱商品.入荷区分 = 0  "

    '物流センター名
    If afIsInputMethod_LogisticsCenter() Then
        '入力方法 = 物流センター単位 の場合
        xSql_TempTable = xSql_TempTable & "    AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = ? "
        xSql_TempTable = xSql_TempTable & "    AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = ? "
        Call xParameterList.AddNumeric(Right(apstrLogisticsCenterValue,4), 4, 0)    '物流ｾﾝﾀｰCD
        Call xParameterList.AddNumeric(Left(apstrLogisticsCenterValue,8), 8, 0)     '物流ｾﾝﾀｰ仕入先CD
    Else
        '入力方法 = 食材単位 の場合
        If Not apIsIncludeLogisticsCenterNoSelect Then
            '選択した物流センターに"全ての物流センター"を含まない場合、選択された物流センターをWhere句に追加
            xSql_TempTable = xSql_TempTable & "            AND ("
            For xIdx = 0 To Ubound(apStrArrShiiresakiCdButsuryuCenterCd)
                If xIdx Then
                    xSql_TempTable = xSql_TempTable & " OR "
                End If
                xSql_TempTable = xSql_TempTable & "               (M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = ? "
                xSql_TempTable = xSql_TempTable & "            AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = ? ) "
                Call xParameterList.AddNumeric(Right(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),4), 4, 0)    '物流ｾﾝﾀｰCD
                Call xParameterList.AddNumeric(Left(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),8), 8, 0)     '仕入先CD
            Next
            xSql_TempTable = xSql_TempTable & "            ) "
        End If
    End If

    '取扱商品グループ
    If apstrHandlingCommodityGroupValue <> "0" Then
        xSql_TempTable = xSql_TempTable & "    AND EXISTS (  "
        xSql_TempTable = xSql_TempTable & "        SELECT "
        xSql_TempTable = xSql_TempTable & "            *  "
        xSql_TempTable = xSql_TempTable & "        FROM "
        xSql_TempTable = xSql_TempTable & "            M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 WITH(NOLOCK) "
        xSql_TempTable = xSql_TempTable & "        WHERE "
        xSql_TempTable = xSql_TempTable & "            M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD = ? "
        xSql_TempTable = xSql_TempTable & "            AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = ? "
        xSql_TempTable = xSql_TempTable & "            AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD = ? "
        xSql_TempTable = xSql_TempTable & "            AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
        xSql_TempTable = xSql_TempTable & "    ) "
        Call xParameterList.AddNumeric(Left(apstrHandlingCommodityGroupValue,8), 8, 0)  '物流ｾﾝﾀｰ仕入先CD
        Call xParameterList.AddNumeric(Mid(apstrHandlingCommodityGroupValue,9,4), 4, 0) '物流ｾﾝﾀｰCD
        Call xParameterList.AddNumeric(Right(apstrHandlingCommodityGroupValue,4), 4, 0) '仕分ｸﾞﾙｰﾌﾟCD(取扱商品グループCD)
    End If

    '発注分類
    If apstrOrderClassificationValue <> "0" Then
        xSql_TempTable = xSql_TempTable & "    AND EXISTS (  "
        xSql_TempTable = xSql_TempTable & "        SELECT "
        xSql_TempTable = xSql_TempTable & "            *  "
        xSql_TempTable = xSql_TempTable & "        FROM "
        xSql_TempTable = xSql_TempTable & "            M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
        xSql_TempTable = xSql_TempTable & "        WHERE "
        xSql_TempTable = xSql_TempTable & "            M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ? "
        xSql_TempTable = xSql_TempTable & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = ? "
        xSql_TempTable = xSql_TempTable & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
        xSql_TempTable = xSql_TempTable & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
        xSql_TempTable = xSql_TempTable & "    ) "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                         '企業CD
        Call xParameterList.AddNumeric(Left(apstrOrderClassificationValue,4), 4, 0)     '業態CD
        Call xParameterList.AddNumeric(Right(apstrOrderClassificationValue,4), 4, 0)    '発注分類CD
    End If

    '仕入先
    If apstrSupplierValue <> "0" Then
        xSql_TempTable = xSql_TempTable & "    AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD = ? "
        Call xParameterList.AddNumeric(apstrSupplierValue, 8, 0)                        '仕入先CD
    End If

    '食材コード
    Select Case aplngIngredientsCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrIngredientsCodeFrom <> "" Then
            xSql_TempTable = xSql_TempTable & " AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = ?"
            Call xParameterList.AddVarchar(apstrIngredientsCodeFrom, 13)        '企業食材CD
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrIngredientsCode <> "" Then
            xArray = Split(apstrIngredientsCode, vbLf)
            xSql_TempTable = xSql_TempTable & " AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql_TempTable = xSql_TempTable & ", ?"
                Else
                    xSql_TempTable = xSql_TempTable & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)          '企業食材CD
            Next
            xSql_TempTable = xSql_TempTable & ")"
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrIngredientsCodeFrom <> "" Then
            xSql_TempTable = xSql_TempTable & " AND CONVERT(Varchar, M_物流ｾﾝﾀｰ取扱商品.企業食材CD) LIKE ?"
            Call xParameterList.AddVarchar(apstrIngredientsCodeFrom & "%", 14)  '企業食材CD
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrIngredientsCodeFrom <> "" Then
            xSql_TempTable = xSql_TempTable & " AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD >= ?"
            Call xParameterList.AddVarchar(apstrIngredientsCodeFrom, 13)        '企業食材CD
        End If
        If apstrIngredientsCodeTo <> "" Then
            xSql_TempTable = xSql_TempTable & " AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD <= ?"
            Call xParameterList.AddVarchar(apstrIngredientsCodeTo, 13)          '企業食材CD
        End If
    End Select

    '一時テーブルを使用するSQL
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    TEMP_食材.店舗CD "                                           '0
    xSql = xSql & "    , ISNULL(M_部門.部門CD,0) AS 部門CD "                        '1
    xSql = xSql & "    , TEMP_食材.企業食材CD "                                     '2
    xSql = xSql & "    , TEMP_食材.企業食材名称 "                                   '3
    xSql = xSql & "    , TEMP_食材.企業食材ｶﾅ名称 "                                 '4
    xSql = xSql & "    , TEMP_食材.規格 "                                           '5
    xSql = xSql & "    , TEMP_食材.発注入数 "                                       '6
    xSql = xSql & "    , TEMP_食材.仕入先CD "                                       '7
    xSql = xSql & "    , ISNULL(M_仕入先営業所設定.営業所CD,0) AS 営業所CD "        '8
    xSql = xSql & "    , TEMP_食材.配送ﾊﾟﾀｰﾝCD "                                    '9
    xSql = xSql & "    , TEMP_食材.大分類CD "                                       '10
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN TEMP_食材.開始日 < TEMP_食材.取扱開始日  "
    xSql = xSql & "        THEN TEMP_食材.取扱開始日  "
    xSql = xSql & "        ELSE TEMP_食材.開始日  "
    xSql = xSql & "        END AS 開始日 "                                          '11
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN TEMP_食材.終了日 <= TEMP_食材.取扱終了日  "
    xSql = xSql & "        THEN TEMP_食材.終了日  "
    xSql = xSql & "        ELSE CONVERT(VARCHAR, DATEADD(DAY, 1, TEMP_食材.取扱終了日), 111)  "
    xSql = xSql & "        END AS 終了日 "                                          '12
    xSql = xSql & "    , TEMP_食材.単価単位 AS 単価単位CD "                         '13
    xSql = xSql & "    , TEMP_単価単位.単位名称 AS 単価単位 "                       '14
    xSql = xSql & "    , TEMP_食材.発注単位 AS 発注単位CD "                         '15
    xSql = xSql & "    , TEMP_発注単位.単位名称 AS 発注単位 "                       '16
    xSql = xSql & "    , CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ "
    xSql = xSql & "         WHEN 1 THEN TEMP_食材.店舗売価 "
    xSql = xSql & "         ELSE TEMP_食材.本部売価 "
    xSql = xSql & "      END AS 単価 "                                              '17
    xSql = xSql & "    , TEMP_食材.店舗名称 "                                       '18
    xSql = xSql & "    , M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD "                            '19
    xSql = xSql & "    , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "                                  '20
    xSql = xSql & "    , M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD  "                     '21
    If aplngRefiner = P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT Then
        '絞込み条件 =「基準日時点で発注勧告数を割る食材のみ表示(設定がない食材は発注勧告数 = 0 で判定)」の場合
        xSql = xSql & "    , ISNULL(M_物流ｾﾝﾀｰ取扱商品.発注勧告数,0) AS 発注勧告数" '22
    Else
        xSql = xSql & "    , M_物流ｾﾝﾀｰ取扱商品.発注勧告数  "                       '22
    End If
    xSql = xSql & "    , " & xAverageShipmentCountSql & " AS 平均出荷数 "           '23
    xSql = xSql & "    , M_企業仕入先.仕入先略称 "                                  '24
    xSql = xSql & "    , TEMP_食材.配送パターン名称 "                               '25
    xSql = xSql & "FROM "
    xSql = xSql & "    #TEMP_THF420_SHOKUZAIDATA AS M_物流ｾﾝﾀｰ取扱商品 WITH(NOLOCK) "
    xSql = xSql & "    LEFT JOIN M_物流ｾﾝﾀｰ営業所店舗関連 WITH(NOLOCK) "
    xSql = xSql & "        ON M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD  "
    xSql = xSql & "        AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD  "
    xSql = xSql & "        AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                                                 FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                                UNION "
    xSql = xSql & "                                               SELECT DISTINCT 新企業CD "
    xSql = xSql & "                                                 FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                              ) "
    xSql = xSql & "    LEFT JOIN M_物流ｾﾝﾀｰ WITH(NOLOCK) "
    xSql = xSql & "        ON M_物流ｾﾝﾀｰ.仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD  "
    xSql = xSql & "        AND M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD  "
    xSql = xSql & "    LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TEMP_食材 "
    xSql = xSql & "        ON TEMP_食材.企業CD = M_物流ｾﾝﾀｰ営業所店舗関連.企業CD  "
    xSql = xSql & "        AND TEMP_食材.店舗CD = M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD  "
    xSql = xSql & "        AND TEMP_食材.仕入先CD = M_物流ｾﾝﾀｰ取扱商品.仕入先CD  "
    xSql = xSql & "        AND TEMP_食材.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD  "
    xSql = xSql & "    INNER JOIN (  "  '食材ごとの仕入先の紐付きは食材：仕入先=1：1であること
    xSql = xSql & "        SELECT "
    xSql = xSql & "              業者CD "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & "            , COUNT(食材ID) 件数  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            業者CD "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 企業食材CD  "
    xSql = xSql & "        HAVING "
    xSql = xSql & "            COUNT(企業食材CD) = 1 "
    xSql = xSql & "    ) TEMP_業者企業食材件数  "
    xSql = xSql & "        ON TEMP_業者企業食材件数.企業CD = TEMP_食材.企業CD  "
    xSql = xSql & "        AND TEMP_業者企業食材件数.業者CD = TEMP_食材.仕入先CD  "
    xSql = xSql & "        AND TEMP_業者企業食材件数.企業食材CD = TEMP_食材.企業食材CD  "
    '※[M_大分類]が削除された場合、締処理時に科目CDが取得できなくなるので[M_大分類]が存在する食材のみ取得する
    xSql = xSql & "    INNER JOIN M_大分類 WITH(NOLOCK) "
    xSql = xSql & "        ON M_大分類.企業CD = TEMP_食材.企業CD  "
    xSql = xSql & "        AND M_大分類.大分類CD = TEMP_食材.大分類CD  "
    xSql = xSql & "    LEFT JOIN M_部門 WITH(NOLOCK) "
    xSql = xSql & "        ON M_部門.企業CD = TEMP_食材.企業CD  "
    xSql = xSql & "        AND M_部門.店舗CD = TEMP_食材.店舗CD  "
    xSql = xSql & "        AND M_部門.終了日付 >= ? "
    Call xParameterList.AddVarchar(apdateOrderingAssumedDate,10)            '発注想定日
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_単価単位 WITH(NOLOCK) "
    xSql = xSql & "        ON TEMP_単価単位.単位CD = TEMP_食材.単価単位  "
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_発注単位 WITH(NOLOCK) "
    xSql = xSql & "        ON TEMP_発注単位.単位CD = TEMP_食材.発注単位  "
    xSql = xSql & "    LEFT JOIN M_企業仕入先 WITH(NOLOCK)  "
    xSql = xSql & "        ON M_企業仕入先.企業CD = TEMP_食材.企業CD  "
    xSql = xSql & "        AND M_企業仕入先.仕入先CD = TEMP_食材.仕入先CD  "
    xSql = xSql & "    LEFT JOIN M_仕入先営業所設定 WITH(NOLOCK) "
    xSql = xSql & "        ON M_仕入先営業所設定.企業CD = TEMP_食材.企業CD  "
    xSql = xSql & "        AND M_仕入先営業所設定.店舗CD = TEMP_食材.店舗CD  "
    xSql = xSql & "        AND M_仕入先営業所設定.仕入先CD = TEMP_食材.仕入先CD  "

    '平均出荷数用JOIN
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "            , 物流ｾﾝﾀｰCD "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & xAverageShipmentCountSql_JoinThisMonth
    xSql = xSql & "        FROM "
    xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F WITH(NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            在庫年月 = ? "
    Call xParameterList.AddVarchar(Left(apdateReferenceDate,7),10)                                  '基準日の年月
    xSql = xSql & "            AND 表示内容CD = 3  "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "            , 物流ｾﾝﾀｰCD "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & "    ) AS TEMP_平均出荷数_当月  "
    xSql = xSql & "        ON TEMP_平均出荷数_当月.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD  "
    xSql = xSql & "        AND TEMP_平均出荷数_当月.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD  "
    xSql = xSql & "        AND TEMP_平均出荷数_当月.企業CD = M_物流ｾﾝﾀｰ取扱商品.企業CD  "
    xSql = xSql & "        AND TEMP_平均出荷数_当月.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
    If Not afIsEndOfTheMonth(apdateReferenceDate) Then
        '基準日が月末日でない場合
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
        xSql = xSql & "            , 企業CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & xAverageShipmentCountSql_JoinLastMonth
        xSql = xSql & "        FROM "
        xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F WITH(NOLOCK) "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            在庫年月 = ? "
        Call xParameterList.AddVarchar(Left(cfFormatDateYMD(DateAdd("m",-1,apdateReferenceDate)),7),10) '基準日の年月-1
        xSql = xSql & "            AND 表示内容CD = 3  "
        xSql = xSql & "        GROUP BY "
        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
        xSql = xSql & "            , 企業CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & "    ) AS TEMP_平均出荷数_前月  "
        xSql = xSql & "        ON TEMP_平均出荷数_前月.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD  "
        xSql = xSql & "        AND TEMP_平均出荷数_前月.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD  "
        xSql = xSql & "        AND TEMP_平均出荷数_前月.企業CD = M_物流ｾﾝﾀｰ取扱商品.企業CD  "
        xSql = xSql & "        AND TEMP_平均出荷数_前月.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
    End If

    xSql = xSql & "WHERE "
    xSql = xSql & "    (TEMP_食材.半製品区分 = 0 OR (TEMP_食材.半製品区分 = 1 AND (TEMP_食材.配送部門CD <> 0 OR (TEMP_食材.配送区分 = 1 AND TEMP_食材.配送部門CD <> 0)))) "

    '表示対象期間(To)より後に開始する食材は表示しない
    xSql = xSql & "    AND TEMP_食材.開始日 <= ? "
    Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredTo,10)'表示対象期間(To)

    '表示対象期間(From)より前に終了する食材は表示しない
    xSql = xSql & "    AND TEMP_食材.終了日 > ? "
    xSql = xSql & "    AND TEMP_食材.取扱終了日 >= ? "
    Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredFrom,10)'表示対象期間(From)
    Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredFrom,10)'表示対象期間(From)

    '※▼週間発注入力(thf110)にて、取扱開始日と新単価開始日が同じ食材を検索した際に
    '    [WH_週間発注入力2014]のPKEY違反が起こるので
    '　　開始日と終了日が同じ日になる食材を取得しないことで、
    '    取扱開始日と新単価開始日が同じ食材が1レコードしか取得されないようにする。
    xSql = xSql & "    AND CASE "
    xSql = xSql & "        WHEN TEMP_食材.開始日 < TEMP_食材.取扱開始日 THEN "
    xSql = xSql & "             TEMP_食材.取扱開始日 "
    xSql = xSql & "        ELSE "
    xSql = xSql & "             TEMP_食材.開始日 "
    xSql = xSql & "        END <> CASE "
    xSql = xSql & "               WHEN TEMP_食材.終了日 <= TEMP_食材.取扱終了日 THEN "
    xSql = xSql & "                    TEMP_食材.終了日 "
    xSql = xSql & "               ELSE "
    xSql = xSql & "                    CONVERT(VARCHAR, DATEADD(DAY, 1, TEMP_食材.取扱終了日), 111) "
    xSql = xSql & "               END"
    If apblnIsTenpo Then
        xSql = xSql & "    AND TEMP_食材.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0) '店舗CD
    End If

    '配送パターン
    If apstrDeliveryPatternValue <> "-999" Then
        xSql = xSql & "    AND TEMP_食材.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(apstrDeliveryPatternValue, 4, 0)                 '配送パターンCD
    End If

    '食材大分類
    If apstrLargeClassificationValue <> "0" Then
        xSql = xSql & "    AND TEMP_食材.大分類CD = ? "
        Call xParameterList.AddNumeric(apstrLargeClassificationValue, 4, 0)             '大分類CD
    End If

    '食材名
    If apstrIngredientsName <> "" Then
        xSql = xSql & " AND (TEMP_食材.企業食材名称 LIKE ? OR TEMP_食材.企業食材ｶﾅ名称 LIKE ? ) "
        Call xParameterList.AddVarchar("%" & apstrIngredientsName & "%", 52)                     '企業食材名称
        Call xParameterList.AddVarchar("%" & cfConvertToHanKana(apstrIngredientsName) & "%", 52) '企業食材名称(ひらがな・カタカナを半角カタカナに変換)
    End If

    '絞込み条件
    If aplngRefiner <> P_CON_REFINER_NOT_SPECIFIED Then
        '絞込み条件 = 「指定無し」でない場合
        Select Case aplngRefiner
        Case P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT
            '「基準日時点で発注勧告数を割る食材のみ表示(設定がない食材は発注勧告数 = 0 で判定)」の場合
            xOrderRecommendationSql = " ISNULL(M_物流ｾﾝﾀｰ取扱商品.発注勧告数,0) "
        Case P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT_SETTING_EXIST
            ' 「基準日時点で発注勧告数を割る食材のみ表示(発注勧告数の設定がある食材のみ)」の場合
            xOrderRecommendationSql = " M_物流ｾﾝﾀｰ取扱商品.発注勧告数 "
        End Select
        xOrderRecommendationConditionSql = " ( "
        If cfMonth(apdateReferenceDate) = cfMonth(apdateDisplayPeriodCoveredTo) Then
            '基準日～表示対象期間Toが同じ月の場合
            For xIdx = CLng(cfDay(apdateReferenceDate)) To CLng(cfDay(apdateDisplayPeriodCoveredTo))
                If xIdx <> CLng(cfDay(apdateReferenceDate)) Then
                    xOrderRecommendationConditionSql = xOrderRecommendationConditionSql & " OR "
                End If
                xOrderRecommendationConditionSql = xOrderRecommendationConditionSql & xOrderRecommendationSql & " > TEMP_発注勧告_当月.数量" & cfZeroFmt(xIdx,2) & " - " & xAverageShipmentCountSql
            Next
        Else
            '基準日～表示対象期間Toが月を跨いでいる場合
            For xIdx = CLng(cfDay(apdateReferenceDate)) To cfGetDaysInMonth(apdateReferenceDate)
                If xIdx <> CLng(cfDay(apdateReferenceDate)) Then
                    xOrderRecommendationConditionSql = xOrderRecommendationConditionSql & " OR "
                End If
                xOrderRecommendationConditionSql = xOrderRecommendationConditionSql & xOrderRecommendationSql & " > TEMP_発注勧告_当月.数量" & cfZeroFmt(xIdx,2) & " - " & xAverageShipmentCountSql
            Next
            For xIdx = 1 To CLng(cfDay(apdateDisplayPeriodCoveredTo))
                xOrderRecommendationConditionSql = xOrderRecommendationConditionSql & " OR " & xOrderRecommendationSql & " > TEMP_発注勧告_翌月.数量" & cfZeroFmt(xIdx,2) & " - " & xAverageShipmentCountSql
            Next
        End If
        xOrderRecommendationConditionSql = xOrderRecommendationConditionSql & " ) "

        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "            *  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F AS TEMP_発注勧告_当月 WITH(NOLOCK) "
        If cfMonth(apdateReferenceDate) <> cfMonth(apdateDisplayPeriodCoveredTo) Then
            '基準日～表示対象期間Toが月を跨いでいる場合
            xSql = xSql & "            LEFT JOIN G_物流ｾﾝﾀｰ在庫F AS TEMP_発注勧告_翌月 WITH(NOLOCK) "
            xSql = xSql & "                ON TEMP_発注勧告_翌月.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD  "
            xSql = xSql & "                AND TEMP_発注勧告_翌月.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD  "
            xSql = xSql & "                AND TEMP_発注勧告_翌月.企業CD = M_物流ｾﾝﾀｰ取扱商品.企業CD  "
            xSql = xSql & "                AND TEMP_発注勧告_翌月.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD  "
            xSql = xSql & "                AND TEMP_発注勧告_翌月.在庫年月 = ? "
            Call xParameterList.AddVarchar(Left(apdateDisplayPeriodCoveredTo,7),7)
            xSql = xSql & "                AND TEMP_発注勧告_翌月.表示内容CD = 6 "
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            TEMP_発注勧告_当月.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD  "
        xSql = xSql & "            AND TEMP_発注勧告_当月.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD  "
        xSql = xSql & "            AND TEMP_発注勧告_当月.企業CD = M_物流ｾﾝﾀｰ取扱商品.企業CD  "
        xSql = xSql & "            AND TEMP_発注勧告_当月.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD  "
        xSql = xSql & "            AND TEMP_発注勧告_当月.在庫年月 = ? "
        Call xParameterList.AddVarchar(Left(apdateReferenceDate,7),7)
        xSql = xSql & "            AND TEMP_発注勧告_当月.表示内容CD = 6  "
        xSql = xSql & "            AND " & xOrderRecommendationConditionSql
        xSql = xSql & "    ) "
    End If

    '発注入力済検索
    If aplngOrderEnteredSearchFlg = 1 Then
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "            *  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            H_発注F WITH(NOLOCK) "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            H_発注F.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                                     FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                    UNION "
    xSql = xSql & "                                   SELECT DISTINCT 新企業CD "
    xSql = xSql & "                                     FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                  ) "
        xSql = xSql & "            AND H_発注F.店舗CD = M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD  "
        xSql = xSql & "            AND H_発注F.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
        xSql = xSql & "            AND H_発注F.納品日 BETWEEN ? AND ? "
        xSql = xSql & "    ) "
        Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("d",1,apdateOrderingAssumedDate)),10)    '発注想定日+1日
        Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredTo,10)                                 '表示対象期間To
    End If

    'タイムアウト90秒設定
    xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT_SHOKUZAI

    '一時テーブル作成のSQLと作成した一時テーブルを使用するSQLを関数で実行できる形に生成
    xSql = cfTwoSqlToOneSql(xSql_TempTable,xSql,xParameterList)

    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afGetShokuzaiData",xSql,xParameterList)
    Set apIngredientsDBResult = cfSelectArrayData(xSql, xParameterList, "afGetShokuzaiData(kensakuLoad_meisai.asp)")
    Select Case apIngredientsDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If apIngredientsDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    xReturn = True

    afGetShokuzaiData = xReturn
End Function

'************************************************************************
'*  関数名      : afIsEndOfTheMonth
'*  機能概要    : 引数の日付が月末かどうか調べる
'*  引数        : YYYY/MM/DD
'*  戻り値      : True：月末、False：月末でない
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Function afIsEndOfTheMonth(vCheckDate)
    Dim xReturn
    xReturn = False
    If cfGetDaysInMonth(vCheckDate) = CLng(cfDay(vCheckDate)) Then
        xReturn = True
    End If
    afIsEndOfTheMonth = xReturn
End Function

'************************************************************************
'*  関数名      : afGetDeliveryData
'*  機能概要    : 配送データ取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 16.7.20  配送設定(臨時)の設定が効かない場合がある不具合を修正 by 田坂
'*              : Rev 16.8.8   臨時の追加配送設定で締時間を過ぎても入力できる不具合を修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 土井
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Function afGetDeliveryData()
    Call csMonitorLog("kensakuLoad_meisai.asp", "afGetDeliveryData")
    '配送設定
    Const CON_IDX_STORECODE                 = 1  '店舗CD
    Const CON_IDX_SUPPLIERCODE              = 2  '仕入先CD
    Const CON_IDX_SALESOFFICECODE           = 3  '営業所CD
    Const CON_IDX_DELIVERYDATE_START        = 4  '納品日開始列
    Const CON_IDX_ORDERCLOSINGTIME          = 11 '発注締時間
    Const CON_IDX_DELIVERYPATTERNCODE       = 12 '配送パターンCD
    Const CON_IDX_SYUKUJITUKYUGYOSETTEI     = 13 '祝祭日休業設定
    Const CON_IDX_ORDERDATESWITCHINGTIME    = 14 '発注日切替時間
    Const CON_IDX_HAISOPATTERNEIGYOSHOCODE  = 15 '配送パターン営業所CD
    Const CON_IDX_HAISOPATTERNTENPOCODE     = 16 '配送パターン店舗CD

    Dim xReturn
    Dim xParameterList
    Dim xSql
    Dim xIdx
    Dim xIdx_Days                               '入力対象期間の日数用インデックス
    Dim xExtraordinaryDeliverySettingDBResult   '臨時配送設定用のDBResult
    Dim xOrderClosingTime                       '発注締時間
    Dim xOrderClosingDateTime                   '発注締日時
    Dim xTempDeliveryDate
    Dim xShiftIdx
    Dim xOrderDateIdx
    Dim xTempOrderDate
    Dim xIdx_ExtraordinaryDeliverySetting       '臨時配送設定用インデックス
    Dim xResult
    Dim xHaisoPatternList_HaisoOK   '配送可能な配送パターン配列
    Dim xHatchuDateTime             '納品日に対する最終発注締時間（確定入力納品日判断用）

    xReturn = False

    Set xParameterList = New ParameterList

    '①仕入先の配送設定情報を取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    M_店舗仕入先選択.企業CD "                                                                                     '0
    xSql = xSql & "    , M_店舗仕入先選択.店舗CD "                                                                                   '1
    xSql = xSql & "    , M_企業仕入先.仕入先CD "                                                                                     '2
    xSql = xSql & "    , ISNULL(M_仕入先営業所設定.営業所CD,0) 営業所CD "                                                            '3
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1) 納品日1 "   '4  日
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2) 納品日2 "   '5  月
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3) 納品日3 "   '6  火
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4) 納品日4 "   '7  水
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5) 納品日5 "   '8  木
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6) 納品日6 "   '9  金
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7) 納品日7 "   '10 土
    xSql = xSql & "    , M_企業仕入先.発注締時間 "                                                                                    '11
    xSql = xSql & "    , ISNULL(TBL_配送.配送ﾊﾟﾀｰﾝCD, 0) 配送ﾊﾟﾀｰﾝCD "                                                                '12
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.祝祭日休業設定,TBL_営業所配送.祝祭日休業設定),TBL_企業配送.祝祭日休業設定) 祝祭日休業設定 "    '13
    xSql = xSql & "    , (SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1) 発注日切替時間 "                                          '14
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.営業所CD,TBL_営業所配送.営業所CD),TBL_企業配送.営業所CD) 配送パターン営業所CD "   '15
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.店舗CD,TBL_営業所配送.店舗CD),TBL_企業配送.店舗CD) 配送パターン店舗CD "           '16
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗仕入先選択 "
    xSql = xSql & "    INNER JOIN M_企業仕入先  "
    xSql = xSql & "        ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD  "
    xSql = xSql & "        AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD  "
    xSql = xSql & "    LEFT JOIN M_仕入先営業所設定  "
    xSql = xSql & "        ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD  "
    xSql = xSql & "        AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD  "
    xSql = xSql & "        AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD  "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD "
    xSql = xSql & "            , 仕入先CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_配送基本2014  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                         FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                        UNION "
    xSql = xSql & "                       SELECT DISTINCT 新企業CD "
    xSql = xSql & "                         FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                      ) "
    xSql = xSql & "            AND 営業所CD = 0  "
    xSql = xSql & "            AND 店舗CD = 0  "
    xSql = xSql & "        UNION  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            M_配送基本2014.企業CD "
    xSql = xSql & "            , M_配送基本2014.仕入先CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_配送基本2014  "
    xSql = xSql & "            INNER JOIN M_仕入先営業所設定  "
    xSql = xSql & "                ON M_配送基本2014.企業CD = M_仕入先営業所設定.企業CD  "
    xSql = xSql & "                AND M_配送基本2014.仕入先CD = M_仕入先営業所設定.仕入先CD  "
    xSql = xSql & "                AND M_配送基本2014.営業所CD = M_仕入先営業所設定.営業所CD  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_配送基本2014.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                                        FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                       UNION "
    xSql = xSql & "                                      SELECT DISTINCT 新企業CD "
    xSql = xSql & "                                        FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                     ) "
    xSql = xSql & "            AND M_配送基本2014.店舗CD = 0  "
    xSql = xSql & "        UNION  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            M_配送基本2014.企業CD "
    xSql = xSql & "            , M_配送基本2014.仕入先CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_配送基本2014  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_配送基本2014.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                                        FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                       UNION "
    xSql = xSql & "                                      SELECT DISTINCT 新企業CD "
    xSql = xSql & "                                        FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                     ) "
    xSql = xSql & "            AND M_配送基本2014.営業所CD = 0  "
    xSql = xSql & "            AND EXISTS (  "
    xSql = xSql & "                SELECT "
    xSql = xSql & "                    *  "
    xSql = xSql & "                FROM "
    xSql = xSql & "                    M_物流ｾﾝﾀｰ営業所店舗関連  "
    xSql = xSql & "                WHERE "
    xSql = xSql & "                    M_配送基本2014.企業CD = M_物流ｾﾝﾀｰ営業所店舗関連.企業CD  "
    xSql = xSql & "                    AND M_配送基本2014.店舗CD = M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD  "
    If afIsInputMethod_LogisticsCenter() Then
        '入力方法 = 物流センター単位 の場合
        xSql = xSql & "    AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
        xSql = xSql & "    AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? "
        Call xParameterList.AddNumeric(Right(apstrLogisticsCenterValue,4), 4, 0)    '物流ｾﾝﾀｰCD
        Call xParameterList.AddNumeric(Left(apstrLogisticsCenterValue,8), 8, 0)     '物流ｾﾝﾀｰ仕入先CD
    Else
        '入力方法 = 食材単位 の場合
        If Not apIsIncludeLogisticsCenterNoSelect Then
            '選択した物流センターに"全ての物流センター"を含まない場合、選択された物流センターをWhere句に追加
            xSql = xSql & "            AND ("
            For xIdx = 0 To Ubound(apStrArrShiiresakiCdButsuryuCenterCd)
                If xIdx Then
                    xSql = xSql & " OR "
                End If
                xSql = xSql & "               (M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
                xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? ) "
                Call xParameterList.AddNumeric(Right(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),4), 4, 0)    '物流ｾﾝﾀｰCD
                Call xParameterList.AddNumeric(Left(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),8), 8, 0)     '仕入先CD
            Next
            xSql = xSql & "            ) "
        End If
    End If
    xSql = xSql & "            ) "
    xSql = xSql & "    ) TBL_配送  "
    xSql = xSql & "        ON M_店舗仕入先選択.企業CD = TBL_配送.企業CD  "
    xSql = xSql & "        AND M_店舗仕入先選択.仕入先CD = TBL_配送.仕入先CD  "
    xSql = xSql & "    LEFT JOIN (SELECT * FROM M_配送基本2014 WHERE 営業所CD=0 AND 店舗CD=0) TBL_企業配送  "
    xSql = xSql & "        ON TBL_配送.企業CD = TBL_企業配送.企業CD  "
    xSql = xSql & "        AND TBL_配送.仕入先CD = TBL_企業配送.仕入先CD  "
    xSql = xSql & "        AND TBL_配送.配送ﾊﾟﾀｰﾝCD = TBL_企業配送.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "    LEFT JOIN (SELECT * FROM M_配送基本2014 WHERE 営業所CD<>0 AND 店舗CD=0) TBL_営業所配送  "
    xSql = xSql & "        ON TBL_配送.企業CD = TBL_営業所配送.企業CD  "
    xSql = xSql & "        AND TBL_配送.仕入先CD = TBL_営業所配送.仕入先CD  "
    xSql = xSql & "        AND M_仕入先営業所設定.営業所CD = TBL_営業所配送.営業所CD  "
    xSql = xSql & "        AND TBL_配送.配送ﾊﾟﾀｰﾝCD = TBL_営業所配送.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "    LEFT JOIN (SELECT * FROM M_配送基本2014 WHERE 営業所CD=0 AND 店舗CD<>0) TBL_店舗配送  "
    xSql = xSql & "        ON TBL_配送.企業CD = TBL_店舗配送.企業CD  "
    xSql = xSql & "        AND TBL_配送.仕入先CD = TBL_店舗配送.仕入先CD  "
    xSql = xSql & "        AND TBL_配送.配送ﾊﾟﾀｰﾝCD = TBL_店舗配送.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        AND TBL_店舗配送.店舗CD IN ( "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD "
    xSql = xSql & "            FROM "
    xSql = xSql & "                M_物流ｾﾝﾀｰ営業所店舗関連  "
    xSql = xSql & "            WHERE "
    xSql = xSql & "                M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & "                AND M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD = M_店舗仕入先選択.店舗CD"
    If afIsInputMethod_LogisticsCenter() Then
        '入力方法 = 物流センター単位 の場合
        xSql = xSql & "    AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
        xSql = xSql & "    AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? "
        Call xParameterList.AddNumeric(Right(apstrLogisticsCenterValue,4), 4, 0)    '物流ｾﾝﾀｰCD
        Call xParameterList.AddNumeric(Left(apstrLogisticsCenterValue,8), 8, 0)     '物流ｾﾝﾀｰ仕入先CD
    Else
        '入力方法 = 食材単位 の場合
        If Not apIsIncludeLogisticsCenterNoSelect Then
            '選択した物流センターに"全ての物流センター"を含まない場合、選択された物流センターをWhere句に追加
            xSql = xSql & "            AND ("
            For xIdx = 0 To Ubound(apStrArrShiiresakiCdButsuryuCenterCd)
                If xIdx Then
                    xSql = xSql & " OR "
                End If
                xSql = xSql & "               (M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
                xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? ) "
                Call xParameterList.AddNumeric(Right(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),4), 4, 0)    '物流ｾﾝﾀｰCD
                Call xParameterList.AddNumeric(Left(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),8), 8, 0)     '仕入先CD
            Next
            xSql = xSql & "            ) "
        End If
    End If
    xSql = xSql & "    )  "

    xSql = xSql & "    LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ  "
    xSql = xSql & "        ON TBL_配送.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD  "
    xSql = xSql & "        AND TBL_配送.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD  "
    xSql = xSql & "        AND TBL_配送.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "

    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗仕入先選択.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                                  FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                 UNION "
    xSql = xSql & "                                SELECT DISTINCT 新企業CD "
    xSql = xSql & "                                  FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                               ) "
    If apblnIsTenpo Then
        '店舗ログインの場合
        xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0) '店舗CD
    Else
        '本部ログインの場合
        xSql = xSql & "    AND M_店舗仕入先選択.店舗CD <> 0 "
    End If

    '店舗発注用の仕入先(物流センター)を除く
    xSql = xSql & "    AND NOT EXISTS (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            *  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_物流ｾﾝﾀｰ営業所店舗関連  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            仕入先CD = M_企業仕入先.仕入先CD  "
    xSql = xSql & "            AND 企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & "    ) "

    '物流センター名
    xSql = xSql & "    AND EXISTS (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            *  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_物流ｾﾝﾀｰ営業所店舗関連  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD = M_店舗仕入先選択.店舗CD"
    If afIsInputMethod_LogisticsCenter() Then
        '入力方法 = 物流センター単位 の場合
        xSql = xSql & "    AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
        xSql = xSql & "    AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? "
        Call xParameterList.AddNumeric(Right(apstrLogisticsCenterValue,4), 4, 0)    '物流ｾﾝﾀｰCD
        Call xParameterList.AddNumeric(Left(apstrLogisticsCenterValue,8), 8, 0)     '物流ｾﾝﾀｰ仕入先CD
    Else
        '入力方法 = 食材単位 の場合
        If Not apIsIncludeLogisticsCenterNoSelect Then
            '選択した物流センターに"全ての物流センター"を含まない場合、選択された物流センターをWhere句に追加
            xSql = xSql & "            AND ("
            For xIdx = 0 To Ubound(apStrArrShiiresakiCdButsuryuCenterCd)
                If xIdx Then
                    xSql = xSql & " OR "
                End If
                xSql = xSql & "               (M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? "
                xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? ) "
                Call xParameterList.AddNumeric(Right(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),4), 4, 0)    '物流ｾﾝﾀｰCD
                Call xParameterList.AddNumeric(Left(apStrArrShiiresakiCdButsuryuCenterCd(xIdx),8), 8, 0)     '仕入先CD
            Next
            xSql = xSql & "            ) "
        End If
    End If
    xSql = xSql & "    )  "

    '仕入先
    If apstrSupplierValue <> "0" Then
        xSql = xSql & "    AND M_店舗仕入先選択.仕入先CD = ? "
        Call xParameterList.AddNumeric(apstrSupplierValue, 8, 0)                        '仕入先CD
    End If

    '配送パターン
    If apstrDeliveryPatternValue <> "-999" Then
        xSql = xSql & "    AND ISNULL(TBL_配送.配送ﾊﾟﾀｰﾝCD, 0) = ? "
        Call xParameterList.AddNumeric(apstrDeliveryPatternValue, 4, 0)                 '配送パターンCD
    End If

    xSql = xSql & "GROUP BY "
    xSql = xSql & "    M_店舗仕入先選択.企業CD "
    xSql = xSql & "    , M_店舗仕入先選択.店舗CD "
    xSql = xSql & "    , M_企業仕入先.仕入先CD "
    xSql = xSql & "    , ISNULL(M_仕入先営業所設定.営業所CD,0) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7) "
    xSql = xSql & "    , M_企業仕入先.発注締時間 "
    xSql = xSql & "    , ISNULL(TBL_配送.配送ﾊﾟﾀｰﾝCD, 0) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.祝祭日休業設定,TBL_営業所配送.祝祭日休業設定),TBL_企業配送.祝祭日休業設定) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.営業所CD,TBL_営業所配送.営業所CD),TBL_企業配送.営業所CD) "
    xSql = xSql & "    , ISNULL(ISNULL(TBL_店舗配送.店舗CD,TBL_営業所配送.店舗CD),TBL_企業配送.店舗CD) "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_企業仕入先.仕入先CD "
    xSql = xSql & "    , ISNULL(TBL_配送.配送ﾊﾟﾀｰﾝCD, 0) "
    xSql = xSql & "    , M_店舗仕入先選択.店舗CD "

    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afGetDeliveryData:1",xSql,xParameterList)
    Set apDeliveryDBResult = cfSelectArrayData(xSql, xParameterList, "afGetDeliveryData(kensakuLoad_meisai.asp)")
    Select Case apDeliveryDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_ERROR_CODE_NODATA_DELIVERYDATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apDeliveryDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    '②仕入先・店舗・配送ﾊﾟﾀｰﾝごとの配送設定情報を取得
    '配送設定オブジェクト用配列を生成
    Redim apObjArrayDeliverySetting(apDeliveryDBResult.RecordCnt -1)
    Set apObjVbs_Order = New vbs_order_cpt

    For xIdx = 0 To apDeliveryDBResult.RecordCnt -1
        xParameterList.Clear()
        '④データ登録のための納品可否区分をセット
        '配送設定オブジェクトを生成
        Set apObjArrayDeliverySetting(xIdx) = New clsDeliverySetting
        apObjArrayDeliverySetting(xIdx).SupplierCode = apDeliveryDBResult.RecordTbl(CON_IDX_SUPPLIERCODE, xIdx)                 '仕入先CD
        apObjArrayDeliverySetting(xIdx).StoreCode = apDeliveryDBResult.RecordTbl(CON_IDX_STORECODE, xIdx)                       '店舗CD
        apObjArrayDeliverySetting(xIdx).DeliveryPatternCode = apDeliveryDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNCODE, xIdx)   '配送パターンCD

        '入力対象期間の日数分ループ
        For xIdx_Days = 0 To apInputPeriodCoveredDayCount

            '指定の仕入先配送パターンが指定納品日で配送可能かチェックする
            xTempDeliveryDate = cfFormatDateYMD(DateAdd("d",apInputPeriodCoveredFromIdx + xIdx_Days,apdateDisplayPeriodCoveredFrom))
            xHatchuDateTime = ""
            xResult = apObjVbs_Order.cfCheckShiiresakiHaisoPossible_HacchuDateTime(apstrWorkCreateDate _
                                                                                  ,"" _
                                                                                  ,aplngLogonKigyoCd _
                                                                                  ,apDeliveryDBResult.RecordTbl(CON_IDX_STORECODE, xIdx) _
                                                                                  ,0 _
                                                                                  ,apDeliveryDBResult.RecordTbl(CON_IDX_SUPPLIERCODE, xIdx) _
                                                                                  ,"" _
                                                                                  ,apDeliveryDBResult.RecordTbl(CON_IDX_SALESOFFICECODE, xIdx) _
                                                                                  ,apDeliveryDBResult.RecordTbl(CON_IDX_DELIVERYPATTERNCODE, xIdx) _
                                                                                  ,apDeliveryDBResult.RecordTbl(CON_IDX_HAISOPATTERNEIGYOSHOCODE, xIdx) _
                                                                                  ,apDeliveryDBResult.RecordTbl(CON_IDX_HAISOPATTERNTENPOCODE, xIdx) _
                                                                                  ,apDeliveryDBResult.RecordTbl(CON_IDX_SYUKUJITUKYUGYOSETTEI, xIdx) _
                                                                                  ,xTempDeliveryDate _
                                                                                  ,apdateOrderingAssumedDate _
                                                                                  ,"" _
                                                                                  ,xHaisoPatternList_HaisoOK _
                                                                                  ,xHatchuDateTime)

                apObjArrayDeliverySetting(xIdx).DeliveryPossibleDivision(apInputPeriodCoveredFromIdx + xIdx_Days) = xResult

        Next'入力対象期間の日数分ループ

    Next '仕入先・店舗・配送ﾊﾟﾀｰﾝごとのループ

    xReturn = True

    afGetDeliveryData = xReturn
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_MeisaiSearch")
    '食材データのインデックス
    Const CON_INGREDIENTS_IDX_STORECODE                     = 0 '店舗CD
    Const CON_INGREDIENTS_IDX_DEPARTMENTCODE                = 1 '部門CD
    Const CON_INGREDIENTS_IDX_INGREDIENTSCODE               = 2 '企業食材CD
    Const CON_INGREDIENTS_IDX_INGREDIENTSNAME               = 3 '企業食材名称
    Const CON_INGREDIENTS_IDX_INGREDIENTSKANANAME           = 4 '企業食材カナ名称
    Const CON_INGREDIENTS_IDX_STANDARD                      = 5 '規格
    Const CON_INGREDIENTS_IDX_NUMBEROFORDERUNIT             = 6 '入数
    Const CON_INGREDIENTS_IDX_SUPPLIERCODE                  = 7 '仕入先CD
    Const CON_INGREDIENTS_IDX_SALESOFFICECODE               = 8 '営業所CD
    Const CON_INGREDIENTS_IDX_DELIVERYPATTERNCODE           = 9 '配送パターンCD
    Const CON_INGREDIENTS_IDX_LARGECLASSIFICATIONCODE       = 10'大分類CD
    Const CON_INGREDIENTS_IDX_STARTDATE                     = 11'開始日
    Const CON_INGREDIENTS_IDX_ENDDATE                       = 12'終了日
    Const CON_INGREDIENTS_IDX_UNITPRICEUNITCODE             = 13'単価単位CD
    Const CON_INGREDIENTS_IDX_UNITPRICEUNIT                 = 14'単価単位
    Const CON_INGREDIENTS_IDX_ORDERUNITCODE                 = 15'発注単位CD
    Const CON_INGREDIENTS_IDX_ORDERUNIT                     = 16'発注単位
    Const CON_INGREDIENTS_IDX_UNITPRICE                     = 17'単価
    Const CON_INGREDIENTS_IDX_STORENAME                     = 18'店舗名
    Const CON_INGREDIENTS_IDX_LOGISTICSCENTERCODE           = 19'物流ｾﾝﾀｰCD
    Const CON_INGREDIENTS_IDX_LOGISTICSCENTERNAME           = 20'物流ｾﾝﾀｰ名
    Const CON_INGREDIENTS_IDX_LOGISTICSCENTERSUPPLIERCODE   = 21'物流ｾﾝﾀｰ仕入先CD
    Const CON_INGREDIENTS_IDX_ORDERRECOMMENDATIONCOUNT      = 22'発注勧告数
    Const CON_INGREDIENTS_IDX_AVERAGESHIPMENTCOUNT          = 23'平均出荷数
    Const CON_INGREDIENTS_IDX_SUPPLIERNAME                  = 24'仕入先名
    Const CON_INGREDIENTS_IDX_DELIVERYPATTERNNAME           = 25'配送パターン名

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx_Shokuzai
    Dim xIdx_DeliverySetting
    Dim xIdx
    Dim xTempDeliveryDate
    Dim xDeliveryPossibleDivision(27)
    
    afInsertWork_MeisaiSearch = False

    Set xParameterList = New ParameterList

    '食材データの取得件数分ループ
    For xIdx_Shokuzai = 0 To apIngredientsDBResult.RecordCnt -1
        '配送データの取得件数分ループ
        For xIdx_DeliverySetting = 0 To Ubound(apObjArrayDeliverySetting)
            '①食材データの配送ﾊﾟﾀｰﾝと配送データの配送ﾊﾟﾀｰﾝのマッチングチェック
            If (CLng(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_STORECODE, xIdx_Shokuzai)) = CLng(apObjArrayDeliverySetting(xIdx_DeliverySetting).StoreCode)) _
                And (CLng(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_SUPPLIERCODE, xIdx_Shokuzai)) = CLng(apObjArrayDeliverySetting(xIdx_DeliverySetting).SupplierCode)) _
                And (CLng(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_DELIVERYPATTERNCODE, xIdx_Shokuzai)) = CLng(apObjArrayDeliverySetting(xIdx_DeliverySetting).DeliveryPatternCode)) Then

                For xIdx = 0 To P_CON_ORDERCOUNT_MAX_INDEX
                    xDeliveryPossibleDivision(xIdx) = apObjArrayDeliverySetting(xIdx_DeliverySetting).DeliveryPossibleDivision(xIdx)
                Next

                '②データ登録のための納品可否区分をセット
                For xIdx = 0 To apInputPeriodCoveredDayCount
                    xTempDeliveryDate = cfFormatDateYMD(DateAdd("d",apInputPeriodCoveredFromIdx + xIdx,apdateDisplayPeriodCoveredFrom))
                    If (xTempDeliveryDate < apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_STARTDATE, xIdx_Shokuzai)) _
                      Or (apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_ENDDATE, xIdx_Shokuzai) =< xTempDeliveryDate) Then
                        '納品日が食材の開始日に満たない場合 または 納品日が食材の終了日を過ぎた場合、使用不可
                        xDeliveryPossibleDivision(apInputPeriodCoveredFromIdx + xIdx)= -1
                    End If
                Next
                
                'パラメータをクリア
                xParameterList.Clear

                '③食材・配送データをワークテーブルに登録
                xSql = ""
                xSql = xSql & "MERGE INTO WH_物流センター用発注入力  "
                xSql = xSql & "    USING (  "
                xSql = xSql & "        SELECT "
                xSql = xSql & "              ? AS SESSIONID "
                xSql = xSql & "            , ? AS 作成日時 "
                xSql = xSql & "            , ? AS サーバー名 "
                xSql = xSql & "            , ? AS 企業CD "
                xSql = xSql & "            , ? AS 店舗CD "
                xSql = xSql & "            , ? AS 部門CD "
                xSql = xSql & "            , ? AS 食材CD "
                xSql = xSql & "            , ? AS 食材名 "
                xSql = xSql & "            , ? AS 食材ｶﾅ名 "
                xSql = xSql & "            , ? AS 規格 "
                xSql = xSql & "            , ? AS 入数 "
                xSql = xSql & "            , ? AS 仕入先CD "
                xSql = xSql & "            , ? AS 営業所CD "
                xSql = xSql & "            , ? AS 配送ﾊﾟﾀｰﾝCD "
                xSql = xSql & "            , ? AS 大分類CD "
                xSql = xSql & "            , ? AS 開始日 "
                xSql = xSql & "            , ? AS 終了日 "
                xSql = xSql & "            , ? AS 単価単位CD "
                xSql = xSql & "            , ? AS 単価単位 "
                xSql = xSql & "            , ? AS 発注単位CD "
                xSql = xSql & "            , ? AS 発注単位 "
                xSql = xSql & "            , ? AS 単価 "
                xSql = xSql & "            , 7 AS 表示区分 "
                For xIdx = 0 To P_CON_ORDERCOUNT_MAX_INDEX
                    xSql = xSql & "            , ? AS 納品日" & xIdx
                Next
                xSql = xSql & "            , ? AS 店舗名 "
                xSql = xSql & "            , ? AS 仕入先名 "
                xSql = xSql & "            , ? AS 配送ﾊﾟﾀｰﾝ名 "
                xSql = xSql & "            , ? AS 物流ｾﾝﾀｰCD "
                xSql = xSql & "            , ? AS 物流ｾﾝﾀｰ名 "
                xSql = xSql & "            , ? AS 物流ｾﾝﾀｰ仕入先CD "
                xSql = xSql & "            , ? AS 平均出荷数 "
                xSql = xSql & "            , ? AS 発注勧告数 "
                xSql = xSql & "            , 0 AS 更新ﾌﾗｸﾞ "
                xSql = xSql & "            , ? AS ﾕｰｻﾞID "
                xSql = xSql & "    ) AS 入力データ  "
                xSql = xSql & "        ON (  "
                xSql = xSql & "            WH_物流センター用発注入力.SESSIONID = 入力データ.SESSIONID  "
                xSql = xSql & "            AND WH_物流センター用発注入力.作成日時 = 入力データ.作成日時  "
                xSql = xSql & "            AND WH_物流センター用発注入力.サーバー名 = 入力データ.サーバー名  "
                xSql = xSql & "            AND WH_物流センター用発注入力.企業CD = 入力データ.企業CD  "
                xSql = xSql & "            AND WH_物流センター用発注入力.店舗CD = 入力データ.店舗CD  "
                xSql = xSql & "            AND WH_物流センター用発注入力.部門CD = 入力データ.部門CD  "
                xSql = xSql & "            AND WH_物流センター用発注入力.食材CD = 入力データ.食材CD  "
                xSql = xSql & "            AND WH_物流センター用発注入力.表示区分 = 入力データ.表示区分 "
                xSql = xSql & "        )  "
                xSql = xSql & "WHEN MATCHED THEN "  '表示対象期間内で新旧単価が切り替わる時は旧単価を表示し、新単価で納品可能な日があれば納品可能で上書きする
                xSql = xSql & "UPDATE SET "
                xSql = xSql & "    終了日 = 入力データ.終了日"
                If apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_STARTDATE, xIdx_Shokuzai) <= apdateOrderingAssumedDate Then
                    xSql = xSql & "    ,単価 = 入力データ.単価"
                End If
                For xIdx = 0 To P_CON_ORDERCOUNT_MAX_INDEX
                    xSql = xSql & "    ,納品日" & xIdx & " = CASE WHEN 入力データ.納品日" & xIdx & " >=1 THEN 入力データ.納品日" & xIdx & " ELSE WH_物流センター用発注入力.納品日" & xIdx & " END "
                Next
                xSql = xSql & "WHEN NOT MATCHED THEN "
                xSql = xSql & "INSERT ( "
                xSql = xSql & "    SESSIONID "
                xSql = xSql & "    , [作成日時] "
                xSql = xSql & "    , [サーバー名] "
                xSql = xSql & "    , [企業CD] "
                xSql = xSql & "    , [店舗CD] "
                xSql = xSql & "    , [部門CD] "
                xSql = xSql & "    , [食材CD] "
                xSql = xSql & "    , [食材名] "
                xSql = xSql & "    , [食材ｶﾅ名] "
                xSql = xSql & "    , [規格] "
                xSql = xSql & "    , [入数] "
                xSql = xSql & "    , [仕入先CD] "
                xSql = xSql & "    , [営業所CD] "
                xSql = xSql & "    , [配送ﾊﾟﾀｰﾝCD] "
                xSql = xSql & "    , [大分類CD] "
                xSql = xSql & "    , [開始日] "
                xSql = xSql & "    , [終了日] "
                xSql = xSql & "    , [単価単位CD] "
                xSql = xSql & "    , [単価単位] "
                xSql = xSql & "    , [発注単位CD] "
                xSql = xSql & "    , [発注単位] "
                xSql = xSql & "    , [単価] "
                xSql = xSql & "    , [表示区分] "
                For xIdx = 0 To P_CON_ORDERCOUNT_MAX_INDEX
                    xSql = xSql & "    , 納品日" & xIdx
                Next
                xSql = xSql & "    , [店舗名] "
                xSql = xSql & "    , [仕入先名] "
                xSql = xSql & "    , [配送ﾊﾟﾀｰﾝ名] "
                xSql = xSql & "    , [物流ｾﾝﾀｰCD] "
                xSql = xSql & "    , [物流ｾﾝﾀｰ名] "
                xSql = xSql & "    , [物流ｾﾝﾀｰ仕入先CD] "
                xSql = xSql & "    , [平均出荷数] "
                xSql = xSql & "    , [発注勧告数] "
                xSql = xSql & "    , [更新ﾌﾗｸﾞ] "
                xSql = xSql & "    , [ﾕｰｻﾞID] "
                xSql = xSql & ") VALUES (  "
                xSql = xSql & "    入力データ.SESSIONID "
                xSql = xSql & "    , 入力データ.[作成日時] "
                xSql = xSql & "    , 入力データ.[サーバー名] "
                xSql = xSql & "    , 入力データ.[企業CD] "
                xSql = xSql & "    , 入力データ.[店舗CD] "
                xSql = xSql & "    , 入力データ.[部門CD] "
                xSql = xSql & "    , 入力データ.[食材CD] "
                xSql = xSql & "    , 入力データ.[食材名] "
                xSql = xSql & "    , 入力データ.[食材ｶﾅ名] "
                xSql = xSql & "    , 入力データ.[規格] "
                xSql = xSql & "    , 入力データ.[入数] "
                xSql = xSql & "    , 入力データ.[仕入先CD] "
                xSql = xSql & "    , 入力データ.[営業所CD] "
                xSql = xSql & "    , 入力データ.[配送ﾊﾟﾀｰﾝCD] "
                xSql = xSql & "    , 入力データ.[大分類CD] "
                xSql = xSql & "    , 入力データ.[開始日] "
                xSql = xSql & "    , 入力データ.[終了日] "
                xSql = xSql & "    , 入力データ.[単価単位CD] "
                xSql = xSql & "    , 入力データ.[単価単位] "
                xSql = xSql & "    , 入力データ.[発注単位CD] "
                xSql = xSql & "    , 入力データ.[発注単位] "
                xSql = xSql & "    , 入力データ.[単価] "
                xSql = xSql & "    , 入力データ.[表示区分] "
                For xIdx = 0 To P_CON_ORDERCOUNT_MAX_INDEX
                    xSql = xSql & "    , 入力データ.納品日" & xIdx
                Next
                xSql = xSql & "    , 入力データ.[店舗名] "
                xSql = xSql & "    , 入力データ.[仕入先名] "
                xSql = xSql & "    , 入力データ.[配送ﾊﾟﾀｰﾝ名] "
                xSql = xSql & "    , 入力データ.[物流ｾﾝﾀｰCD] "
                xSql = xSql & "    , 入力データ.[物流ｾﾝﾀｰ名] "
                xSql = xSql & "    , 入力データ.[物流ｾﾝﾀｰ仕入先CD] "
                xSql = xSql & "    , 入力データ.[平均出荷数] "
                xSql = xSql & "    , 入力データ.[発注勧告数] "
                xSql = xSql & "    , 入力データ.[更新ﾌﾗｸﾞ] "
                xSql = xSql & "    , 入力データ.[ﾕｰｻﾞID] "
                xSql = xSql & ");"

                Call xParameterList.AddVarchar(Session.SessionID, 20)                                                                                   'SESSIONID
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                                                                                 '作成日時
                Call xParameterList.AddVarchar(apServerName, 20)                                                                                        'サーバー名
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                                                                 '企業CD
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_STORECODE, xIdx_Shokuzai), 4, 0)                     '店舗CD
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_DEPARTMENTCODE, xIdx_Shokuzai), 4, 0)                '部門CD
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_INGREDIENTSCODE, xIdx_Shokuzai), 13)                 '食材CD
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_INGREDIENTSNAME, xIdx_Shokuzai), 50)                 '食材名
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_INGREDIENTSKANANAME, xIdx_Shokuzai), 50)             '食材ｶﾅ名
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_STANDARD, xIdx_Shokuzai), 20)                        '規格
                Call xParameterList.AddMoney(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_NUMBEROFORDERUNIT, xIdx_Shokuzai))                     '入数
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_SUPPLIERCODE, xIdx_Shokuzai), 8, 0)                  '仕入先CD
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_SALESOFFICECODE, xIdx_Shokuzai), 8, 0)               '営業所CD
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_DELIVERYPATTERNCODE, xIdx_Shokuzai), 4, 0)           '配送ﾊﾟﾀｰﾝCD
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_LARGECLASSIFICATIONCODE, xIdx_Shokuzai), 4, 0)       '大分類CD
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_STARTDATE, xIdx_Shokuzai), 10)                       '開始日
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_ENDDATE, xIdx_Shokuzai), 10)                         '終了日
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_UNITPRICEUNITCODE, xIdx_Shokuzai), 4, 0)             '単価単位CD
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_UNITPRICEUNIT, xIdx_Shokuzai), 10)                   '単価単位
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_ORDERUNITCODE, xIdx_Shokuzai), 4, 0)                 '発注単位CD
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_ORDERUNIT, xIdx_Shokuzai), 10)                       '発注単位
                Call xParameterList.AddMoney(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_UNITPRICE, xIdx_Shokuzai))                             '単価
                For xIdx = 0 To P_CON_ORDERCOUNT_MAX_INDEX
                    Call xParameterList.AddNumeric(xDeliveryPossibleDivision(xIdx), 2, 0)                                                               '納品日0～納品日27
                Next
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_STORENAME, xIdx_Shokuzai), 50)                       '店舗名
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_SUPPLIERNAME, xIdx_Shokuzai), 30)                    '仕入先名
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_DELIVERYPATTERNNAME, xIdx_Shokuzai), 20)             '配送ﾊﾟﾀｰﾝ名
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_LOGISTICSCENTERCODE, xIdx_Shokuzai), 4, 0)           '物流ｾﾝﾀｰCD
                Call xParameterList.AddVarchar(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_LOGISTICSCENTERNAME, xIdx_Shokuzai), 50)             '物流ｾﾝﾀｰ名
                Call xParameterList.AddNumeric(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_LOGISTICSCENTERSUPPLIERCODE, xIdx_Shokuzai), 8, 0)   '物流ｾﾝﾀｰ仕入先CD
                Call xParameterList.AddMoney(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_AVERAGESHIPMENTCOUNT, xIdx_Shokuzai))                  '平均出荷数
                Call xParameterList.AddMoney(apIngredientsDBResult.RecordTbl(CON_INGREDIENTS_IDX_ORDERRECOMMENDATIONCOUNT, xIdx_Shokuzai))              '発注勧告数
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)                                                                                     'ﾕｰｻﾞID

                'RECOMPILE無しに設定する
                xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

                Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afInsertWork_MeisaiSearch",xSql,xParameterList)
                'INSERT実行
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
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
                    afInsertWork_MeisaiSearch = False
                    Exit Function
                End Select
            End If
        Next
    Next

    Set xParameterList = Nothing
    afInsertWork_MeisaiSearch = True
    
End Function

Function afCheckIngredientsSetting()
'************************************************************************
'*  関数名      : Function afCheckIngredientsSetting
'*  機能概要    : 食材設定チェック
'*  引数        : 無し
'*  戻り値      : True：チェックOK、False：チェックNG
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afCheckIngredientsSetting")
    Dim xSql
    Dim xParameterList

    afCheckIngredientsSetting = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT DISTINCT "
    xSql = xSql & "      WH_物流センター用発注入力.食材CD "
    xSql = xSql & "    , WH_物流センター用発注入力.食材名  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_物流センター用発注入力  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_物流センター用発注入力.SESSIONID = ? "
    xSql = xSql & "    AND WH_物流センター用発注入力.作成日時 = ? "
    xSql = xSql & "    AND WH_物流センター用発注入力.サーバー名 = ? "
    xSql = xSql & "    AND WH_物流センター用発注入力.表示区分 = 7  "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    WH_物流センター用発注入力.食材CD "
    xSql = xSql & "    , WH_物流センター用発注入力.食材名 "
    xSql = xSql & "    , WH_物流センター用発注入力.物流ｾﾝﾀｰCD  "
    xSql = xSql & "HAVING "
    xSql = xSql & "    COUNT(WH_物流センター用発注入力.物流ｾﾝﾀｰCD) > 1 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名
    
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afCheckIngredientsSetting",xSql,xParameterList)
    Set apDBResult_MultipleStoreIngredients = cfSelectArrayData(xSql, xParameterList, "afCheckIngredientsSetting(kensakuLoad_meisai.asp)")
    Select Case apDBResult_MultipleStoreIngredients.Code
    Case SQL_SUCCESS
        '取得対象データに物流センター単位で「店舗：食材＝1：1」とならない食材データが存在する
        aplngResultCode = P_CON_RESULT_CODE_INGREDIENTSSETTING_CHECKERROR
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apDBResult_MultipleStoreIngredients.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCheckIngredientsSetting = True
    
End Function

Function afUpdateWork_OrderData()
'************************************************************************
'*  関数名      : Function afUpdateWork_OrderData
'*  機能概要    : ワークテーブルの発注データを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 16.8.25  不要なJOIN条件を削除 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_OrderData")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSql_UpdateOrderCount
    Dim xSql_SelectOrderCount
    Dim xSql_UpdateDeliveryDate
    Dim xSql_SelectStoreHoliday
    Dim xIdx
    
    afUpdateWork_OrderData = False

    Set xParameterList = New ParameterList

    For xIdx = 0 To apDisplayPeriodCoveredDayCount
        If xIdx <> 0 Then
            xSql_UpdateOrderCount = xSql_UpdateOrderCount & ","
        End If
        xSql_UpdateOrderCount = xSql_UpdateOrderCount & " 発注量" & xIdx & " = TEMP_発注F.発注量" & xIdx & " * WH_物流センター用発注入力.入数 "
        xSql_SelectOrderCount = xSql_SelectOrderCount & ", SUM(CASE H_発注F.納品日 WHEN '" & DateAdd("d",xIdx,apdateDisplayPeriodCoveredFrom) & "' THEN H_発注F.発注数量 END) AS 発注量" & xIdx
        xSql_UpdateDeliveryDate = xSql_UpdateDeliveryDate & ",納品日" & xIdx & " = CASE TEMP_店休日.店休日" & xIdx & " WHEN 1 THEN 0 ELSE 納品日" & xIdx & " END "
        xSql_SelectStoreHoliday = xSql_SelectStoreHoliday & ",CASE M_店休日.年月日 WHEN '" & DateAdd("d",xIdx,apdateDisplayPeriodCoveredFrom) & "' THEN 1 ELSE 0 END AS 店休日" & xIdx
    Next

    xSql = ""
    xSql = xSql & "UPDATE WH_物流センター用発注入力 "
    xSql = xSql & "SET "
    xSql = xSql & xSql_UpdateOrderCount
    xSql = xSql & xSql_UpdateDeliveryDate
    xSql = xSql & " FROM "
    xSql = xSql & "    WH_物流センター用発注入力  "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              H_発注F.企業CD "
    xSql = xSql & "            , H_発注F.店舗CD "
    xSql = xSql & "            , H_発注F.部門CD "
    xSql = xSql & "            , H_発注F.企業食材CD "
    xSql = xSql & "            , H_発注F.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , H_発注F.科目CD "
    xSql = xSql & xSql_SelectOrderCount
    xSql = xSql & "        FROM "
    xSql = xSql & "            H_発注F "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            H_発注F.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                                 FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                UNION "
    xSql = xSql & "                               SELECT DISTINCT 新企業CD "
    xSql = xSql & "                                 FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                              ) "
    If apblnIsTenpo Then
        xSql = xSql & "            AND H_発注F.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD
    End If
    xSql = xSql & "            AND H_発注F.納品日 BETWEEN ? AND ? "
	Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredFrom, 10)  '表示対象期間(From)
	Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredTo, 10)    '表示対象期間(To)
    xSql = xSql & "            AND NOT EXISTS (  "
    xSql = xSql & "                SELECT "
    xSql = xSql & "                    *  "
    xSql = xSql & "                FROM "
    xSql = xSql & "                    G_物流ｾﾝﾀｰ入出荷伝票F  "
    xSql = xSql & "                WHERE "
    xSql = xSql & "                    G_物流ｾﾝﾀｰ入出荷伝票F.企業CD = H_発注F.企業CD  "
    xSql = xSql & "                    AND G_物流ｾﾝﾀｰ入出荷伝票F.企業伝票番号 = H_発注F.企業伝票番号 "
    xSql = xSql & "            ) "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            H_発注F.企業CD "
    xSql = xSql & "            , H_発注F.店舗CD "
    xSql = xSql & "            , H_発注F.部門CD "
    xSql = xSql & "            , H_発注F.企業食材CD "
    xSql = xSql & "            , H_発注F.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , H_発注F.科目CD "
    xSql = xSql & "    ) AS TEMP_発注F  "
    xSql = xSql & "        ON TEMP_発注F.企業CD = WH_物流センター用発注入力.企業CD  "
    xSql = xSql & "        AND TEMP_発注F.店舗CD = WH_物流センター用発注入力.店舗CD  "
    xSql = xSql & "        AND TEMP_発注F.部門CD = WH_物流センター用発注入力.部門CD  "
    xSql = xSql & "        AND TEMP_発注F.企業食材CD = WH_物流センター用発注入力.食材CD  "
    xSql = xSql & "        AND TEMP_発注F.配送ﾊﾟﾀｰﾝCD = WH_物流センター用発注入力.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        AND TEMP_発注F.科目CD = 0 "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_店休日.企業CD "
    xSql = xSql & "            , M_店休日.店舗CD "
    xSql = xSql & xSql_SelectStoreHoliday
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_店休日  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_店休日.企業CD IN (SELECT DISTINCT 旧企業CD "
    xSql = xSql & "                                  FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                                 UNION "
    xSql = xSql & "                                SELECT DISTINCT 新企業CD "
    xSql = xSql & "                                  FROM MNT_イートアンド新旧企業店舗情報 WITH(NOLOCK) "
    xSql = xSql & "                               ) "
    If apblnIsTenpo Then
        xSql = xSql & "            AND M_店休日.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD
    End If
    xSql = xSql & "            AND M_店休日.年月日 BETWEEN ? AND ? "
	Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredFrom, 10)  '表示対象期間(From)
	Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredTo, 10)    '表示対象期間(To)
    xSql = xSql & "            AND M_店休日.納品区分 = 1 "
    xSql = xSql & "    ) AS TEMP_店休日 "
    xSql = xSql & "        ON TEMP_店休日.企業CD = WH_物流センター用発注入力.企業CD  "
    xSql = xSql & "        AND TEMP_店休日.店舗CD = WH_物流センター用発注入力.店舗CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [SESSIONID] = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [表示区分] = 7 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名

    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afUpdateWork_OrderData",xSql,xParameterList)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_OrderData(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        afUpdateWork_OrderData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afUpdateWork_OrderData = True
    
End Function

Function afInsertWork_InventoryData()
'************************************************************************
'*  関数名      : Function afInsertWork_InventoryData
'*  機能概要    : ワークテーブルに在庫データ用のレコードを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 表示区分1～6のレコードを作成する(値は後続の処理で更新)
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InventoryData")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_InventoryData = False

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WH_物流センター用発注入力(  "
    xSql = xSql & "    SESSIONID "
    xSql = xSql & "    , [作成日時] "
    xSql = xSql & "    , [サーバー名] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [食材CD] "
    xSql = xSql & "    , [仕入先CD] "
    xSql = xSql & "    , [大分類CD] "
    xSql = xSql & "    , [表示区分] "
    xSql = xSql & "    , [物流ｾﾝﾀｰCD] "
    xSql = xSql & "    , [物流ｾﾝﾀｰ仕入先CD] "
    xSql = xSql & "    , [平均出荷数] "
    xSql = xSql & "    , [ﾕｰｻﾞID] "
    xSql = xSql & ")  "

    xSql = xSql & "SELECT "
    xSql = xSql & "    SESSIONID "
    xSql = xSql & "    , [作成日時] "
    xSql = xSql & "    , [サーバー名] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [食材CD] "
    xSql = xSql & "    , [仕入先CD] "
    xSql = xSql & "    , [大分類CD] "
    xSql = xSql & "    , TEMP.[表示区分] "
    xSql = xSql & "    , [物流ｾﾝﾀｰCD] "
    xSql = xSql & "    , [物流ｾﾝﾀｰ仕入先CD] "
    xSql = xSql & "    , [平均出荷数] "
    xSql = xSql & "    , [ﾕｰｻﾞID]  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_物流センター用発注入力  "
    xSql = xSql & "    CROSS JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            1 AS 表示区分  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            2 AS 表示区分  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            3 AS 表示区分  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            4 AS 表示区分  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            5 AS 表示区分  "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            6 AS 表示区分 "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            8 AS 表示区分 "
    xSql = xSql & "    ) TEMP "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名

    'INSERT実行
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afInsertWork_InventoryData",xSql,xParameterList)
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_InventoryData(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        afInsertWork_InventoryData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing
    afInsertWork_InventoryData = True
    
End Function

Function afUpdateWork_InventoryData()
'************************************************************************
'*  関数名      : Function afUpdateWork_InventoryData
'*  機能概要    : ワークテーブルの在庫データを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 16.7.26  表示区分 = 2(入荷数)の集計誤りを修正 by 吉村
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_InventoryData")
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx_Day                    'インデックス(表示期間ループ用)
    Dim xTempDate
    Dim xTempStockTableName         '在庫テーブル名
    Dim xNextMonthFlg               '月跨ぎフラグ
    Dim xIdx_Sql                    'インデックス(表示区分ループ用)
    Dim xUpdateContent              '更新内容
    Dim xAverageShipmentCountDays   '平均出荷数の日数
    Dim xAddOrderCount              '加算する発注数
    Dim xAddShipmentCount           '加算する出荷数
    
    afUpdateWork_InventoryData = False

    Set xParameterList = New ParameterList

    '表示区分毎に更新処理を行う
    '表示区分 = 1：入荷予定数
    '表示区分 = 2：入荷数
    '表示区分 = 3：出荷数
    '表示区分 = 4：伝なし出荷(伝なし出庫数)
    '表示区分 = 5：伝なし移動数
    '表示区分 = 6：理論在庫数
    '表示区分 = 7：発注数(ここでは更新しない)
    '表示区分 = 8：実在庫数
    For xIdx_Sql = 1 To 8
        If (afIsInputMethod_LogisticsCenter() And xIdx_Sql = 5) Or xIdx_Sql = 7 Then
            '(入力方法 = 物流センター単位 かつ xIdx_Sql = 5(伝なし移動数))またはxIdx_Sql = 7(発注数)の場合は更新処理不要
        Else
            xParameterList.Clear()
            xSql = ""
            xSql = xSql & "UPDATE WH_物流センター用発注入力  "
            xSql = xSql & "SET "

            '表示対象期間の日数分ループして更新項目部分を生成
            xNextMonthFlg = False
            For xIdx_Day = 0 To apDisplayPeriodCoveredDayCount
                xTempDate = cfFormatDateYMD(DateAdd("d",xIdx_Day,apdateDisplayPeriodCoveredFrom))   '表示対象期間From～Toの日付をセット
                If cfMonth(apdateDisplayPeriodCoveredFrom) = cfMonth(xTempDate) Then
                    '表示対象期間Fromと月部分が同じ場合
                    xTempStockTableName = "TMP_在庫当月"
                Else
                    '表示対象期間Fromと月部分が違う場合(月跨ぎ)
                    xTempStockTableName = "TMP_在庫翌月"
                    xNextMonthFlg = True
                End If
                If xIdx_Day Then
                    xSql = xSql & ","
                End If

                Select Case xIdx_Sql
                Case 3
                    '表示区分 = 3(出荷数)
                    If (cfFormatDateYMD(Now()) <= xTempDate) Then
                        'システム日付以降の場合かつ平均出荷数<>0の場合、平均出荷数をセット
                        xUpdateContent = "CASE WHEN ISNULL(WH_物流センター用発注入力.平均出荷数,0) = 0 THEN NULL ELSE WH_物流センター用発注入力.平均出荷数 END "
                    Else
                        '出荷数はG_物流ｾﾝﾀｰ在庫Fにマイナスで入っているので"-"を付けてプラスにする
                        xUpdateContent = "-" & xTempStockTableName & ".数量" & cfDay(xTempDate)
                    End If
                Case 4
                    '表示区分 = 4(伝なし出荷(伝なし出庫数))
                    '伝なし出荷(伝なし出庫数)はG_物流ｾﾝﾀｰ在庫Fにマイナスで入っているので"-"を付けてプラスにする
                    xUpdateContent = "-" & xTempStockTableName & ".数量" & cfDay(xTempDate)
                Case 5
                    '表示区分 = 5(伝なし移動数)
                    xUpdateContent = "TMP_伝なし移動数.数量" & xIdx_Day
                Case Else
                    xUpdateContent = xTempStockTableName & ".数量" & cfDay(xTempDate)
                End Select
                xSql = xSql & "    WH_物流センター用発注入力.発注量" & xIdx_Day & " = CEILING(" & xUpdateContent & ")"
            Next

            xSql = xSql & " FROM "
            xSql = xSql & "    WH_物流センター用発注入力  "
            If xIdx_Sql <> 5 Then
                '「伝なし移動数」以外の場合
                If xIdx_Sql = 3 Then
                    '表示区分 = 3(出荷数)の場合
                    '営業所別に在庫データが存在するため集計
                    'TODO：TMP_在庫当月とTMP_在庫翌月を1回のJOINで取れないか検討
                    xSql = xSql & "    LEFT JOIN (  "
                    xSql = xSql & "        SELECT "
                    xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                    xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                    xSql = xSql & "            , 企業CD "
                    xSql = xSql & "            , 企業食材CD "
                    xSql = xSql & "            , 在庫年月 "
                    xSql = xSql & "            , 表示内容CD "
                    xSql = xSql & "            , SUM(数量01) AS 数量01 "
                    xSql = xSql & "            , SUM(数量02) AS 数量02 "
                    xSql = xSql & "            , SUM(数量03) AS 数量03 "
                    xSql = xSql & "            , SUM(数量04) AS 数量04 "
                    xSql = xSql & "            , SUM(数量05) AS 数量05 "
                    xSql = xSql & "            , SUM(数量06) AS 数量06 "
                    xSql = xSql & "            , SUM(数量07) AS 数量07 "
                    xSql = xSql & "            , SUM(数量08) AS 数量08 "
                    xSql = xSql & "            , SUM(数量09) AS 数量09 "
                    xSql = xSql & "            , SUM(数量10) AS 数量10 "
                    xSql = xSql & "            , SUM(数量11) AS 数量11 "
                    xSql = xSql & "            , SUM(数量12) AS 数量12 "
                    xSql = xSql & "            , SUM(数量13) AS 数量13 "
                    xSql = xSql & "            , SUM(数量14) AS 数量14 "
                    xSql = xSql & "            , SUM(数量15) AS 数量15 "
                    xSql = xSql & "            , SUM(数量16) AS 数量16 "
                    xSql = xSql & "            , SUM(数量17) AS 数量17 "
                    xSql = xSql & "            , SUM(数量18) AS 数量18 "
                    xSql = xSql & "            , SUM(数量19) AS 数量19 "
                    xSql = xSql & "            , SUM(数量20) AS 数量20 "
                    xSql = xSql & "            , SUM(数量21) AS 数量21 "
                    xSql = xSql & "            , SUM(数量22) AS 数量22 "
                    xSql = xSql & "            , SUM(数量23) AS 数量23 "
                    xSql = xSql & "            , SUM(数量24) AS 数量24 "
                    xSql = xSql & "            , SUM(数量25) AS 数量25 "
                    xSql = xSql & "            , SUM(数量26) AS 数量26 "
                    xSql = xSql & "            , SUM(数量27) AS 数量27 "
                    xSql = xSql & "            , SUM(数量28) AS 数量28 "
                    xSql = xSql & "            , SUM(数量29) AS 数量29 "
                    xSql = xSql & "            , SUM(数量30) AS 数量30 "
                    xSql = xSql & "            , SUM(数量31) AS 数量31 "
                    xSql = xSql & "        FROM "
                    xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F  "
                    xSql = xSql & "        GROUP BY "
                    xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                    xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                    xSql = xSql & "            , 企業CD "
                    xSql = xSql & "            , 企業食材CD "
                    xSql = xSql & "            , 在庫年月 "
                    xSql = xSql & "            , 表示内容CD "
                    xSql = xSql & "    ) AS TMP_在庫当月 "
                ElseIf xIdx_Sql = 2 Then
                    '表示区分 = 2(入荷数)の場合
                    '表示内容CD IN (2,8) で集計
                    xSql = xSql & "    LEFT JOIN (  "
                    xSql = xSql & "        SELECT "
                    xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                    xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                    xSql = xSql & "            , 企業CD "
                    xSql = xSql & "            , 企業食材CD "
                    xSql = xSql & "            , 在庫年月 "
                    xSql = xSql & "            , SUM(数量01) AS 数量01 "
                    xSql = xSql & "            , SUM(数量02) AS 数量02 "
                    xSql = xSql & "            , SUM(数量03) AS 数量03 "
                    xSql = xSql & "            , SUM(数量04) AS 数量04 "
                    xSql = xSql & "            , SUM(数量05) AS 数量05 "
                    xSql = xSql & "            , SUM(数量06) AS 数量06 "
                    xSql = xSql & "            , SUM(数量07) AS 数量07 "
                    xSql = xSql & "            , SUM(数量08) AS 数量08 "
                    xSql = xSql & "            , SUM(数量09) AS 数量09 "
                    xSql = xSql & "            , SUM(数量10) AS 数量10 "
                    xSql = xSql & "            , SUM(数量11) AS 数量11 "
                    xSql = xSql & "            , SUM(数量12) AS 数量12 "
                    xSql = xSql & "            , SUM(数量13) AS 数量13 "
                    xSql = xSql & "            , SUM(数量14) AS 数量14 "
                    xSql = xSql & "            , SUM(数量15) AS 数量15 "
                    xSql = xSql & "            , SUM(数量16) AS 数量16 "
                    xSql = xSql & "            , SUM(数量17) AS 数量17 "
                    xSql = xSql & "            , SUM(数量18) AS 数量18 "
                    xSql = xSql & "            , SUM(数量19) AS 数量19 "
                    xSql = xSql & "            , SUM(数量20) AS 数量20 "
                    xSql = xSql & "            , SUM(数量21) AS 数量21 "
                    xSql = xSql & "            , SUM(数量22) AS 数量22 "
                    xSql = xSql & "            , SUM(数量23) AS 数量23 "
                    xSql = xSql & "            , SUM(数量24) AS 数量24 "
                    xSql = xSql & "            , SUM(数量25) AS 数量25 "
                    xSql = xSql & "            , SUM(数量26) AS 数量26 "
                    xSql = xSql & "            , SUM(数量27) AS 数量27 "
                    xSql = xSql & "            , SUM(数量28) AS 数量28 "
                    xSql = xSql & "            , SUM(数量29) AS 数量29 "
                    xSql = xSql & "            , SUM(数量30) AS 数量30 "
                    xSql = xSql & "            , SUM(数量31) AS 数量31 "
                    xSql = xSql & "        FROM "
                    xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F  "
                    xSql = xSql & "        WHERE "
                    xSql = xSql & "            表示内容CD IN (2,8)"
                    xSql = xSql & "        GROUP BY "
                    xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                    xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                    xSql = xSql & "            , 企業CD "
                    xSql = xSql & "            , 企業食材CD "
                    xSql = xSql & "            , 在庫年月 "
                    xSql = xSql & "    ) AS TMP_在庫当月"
                Else
                    xSql = xSql & "    LEFT JOIN G_物流ｾﾝﾀｰ在庫F AS TMP_在庫当月 "
                End If
                xSql = xSql & "        ON TMP_在庫当月.物流ｾﾝﾀｰ仕入先CD = WH_物流センター用発注入力.物流ｾﾝﾀｰ仕入先CD  "
                xSql = xSql & "        AND TMP_在庫当月.物流ｾﾝﾀｰCD= WH_物流センター用発注入力.物流ｾﾝﾀｰCD  "
                xSql = xSql & "        AND TMP_在庫当月.企業CD= WH_物流センター用発注入力.企業CD "
                xSql = xSql & "        AND TMP_在庫当月.企業食材CD = WH_物流センター用発注入力.食材CD "
                xSql = xSql & "        AND TMP_在庫当月.在庫年月 = ? "
                Call xParameterList.AddVarchar(Left(apdateDisplayPeriodCoveredFrom,7), 7)   '在庫年月
                Select Case xIdx_Sql
                Case 2
                    '表示区分 = 2(入荷数)の場合、表示内容CDは指定済み
                Case 8
                    '表示区分 = 8(実在庫数)の場合
                    xSql = xSql & "        AND TMP_在庫当月.表示内容CD = 5 "
                Case Else
                    xSql = xSql & "        AND TMP_在庫当月.表示内容CD = ? "
                    Call xParameterList.AddNumeric(xIdx_Sql,2,0)                            '表示内容CD
                End Select

                If xNextMonthFlg Then
                    '表示対象期間が月を跨ぐ場合
                    If xIdx_Sql = 3 Then
                        '表示区分 = 3(出荷数)の場合
                        '営業所別に在庫データが存在するため集計
                        xSql = xSql & "    LEFT JOIN (  "
                        xSql = xSql & "        SELECT "
                        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                        xSql = xSql & "            , 企業CD "
                        xSql = xSql & "            , 企業食材CD "
                        xSql = xSql & "            , 在庫年月 "
                        xSql = xSql & "            , 表示内容CD "
                        xSql = xSql & "            , SUM(数量01) AS 数量01 "
                        xSql = xSql & "            , SUM(数量02) AS 数量02 "
                        xSql = xSql & "            , SUM(数量03) AS 数量03 "
                        xSql = xSql & "            , SUM(数量04) AS 数量04 "
                        xSql = xSql & "            , SUM(数量05) AS 数量05 "
                        xSql = xSql & "            , SUM(数量06) AS 数量06 "
                        xSql = xSql & "            , SUM(数量07) AS 数量07 "
                        xSql = xSql & "            , SUM(数量08) AS 数量08 "
                        xSql = xSql & "            , SUM(数量09) AS 数量09 "
                        xSql = xSql & "            , SUM(数量10) AS 数量10 "
                        xSql = xSql & "            , SUM(数量11) AS 数量11 "
                        xSql = xSql & "            , SUM(数量12) AS 数量12 "
                        xSql = xSql & "            , SUM(数量13) AS 数量13 "
                        xSql = xSql & "            , SUM(数量14) AS 数量14 "
                        xSql = xSql & "            , SUM(数量15) AS 数量15 "
                        xSql = xSql & "            , SUM(数量16) AS 数量16 "
                        xSql = xSql & "            , SUM(数量17) AS 数量17 "
                        xSql = xSql & "            , SUM(数量18) AS 数量18 "
                        xSql = xSql & "            , SUM(数量19) AS 数量19 "
                        xSql = xSql & "            , SUM(数量20) AS 数量20 "
                        xSql = xSql & "            , SUM(数量21) AS 数量21 "
                        xSql = xSql & "            , SUM(数量22) AS 数量22 "
                        xSql = xSql & "            , SUM(数量23) AS 数量23 "
                        xSql = xSql & "            , SUM(数量24) AS 数量24 "
                        xSql = xSql & "            , SUM(数量25) AS 数量25 "
                        xSql = xSql & "            , SUM(数量26) AS 数量26 "
                        xSql = xSql & "            , SUM(数量27) AS 数量27 "
                        xSql = xSql & "            , SUM(数量28) AS 数量28 "
                        xSql = xSql & "            , SUM(数量29) AS 数量29 "
                        xSql = xSql & "            , SUM(数量30) AS 数量30 "
                        xSql = xSql & "            , SUM(数量31) AS 数量31 "
                        xSql = xSql & "        FROM "
                        xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F  "
                        xSql = xSql & "        GROUP BY "
                        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                        xSql = xSql & "            , 企業CD "
                        xSql = xSql & "            , 企業食材CD "
                        xSql = xSql & "            , 在庫年月 "
                        xSql = xSql & "            , 表示内容CD "
                        xSql = xSql & "    ) AS TMP_在庫翌月 "
                    ElseIf xIdx_Sql = 2 Then
                        '表示区分 = 2(入荷数)の場合
                        '表示内容CD IN (2,8) で集計
                        xSql = xSql & "    LEFT JOIN (  "
                        xSql = xSql & "        SELECT "
                        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                        xSql = xSql & "            , 企業CD "
                        xSql = xSql & "            , 企業食材CD "
                        xSql = xSql & "            , 在庫年月 "
                        xSql = xSql & "            , SUM(数量01) AS 数量01 "
                        xSql = xSql & "            , SUM(数量02) AS 数量02 "
                        xSql = xSql & "            , SUM(数量03) AS 数量03 "
                        xSql = xSql & "            , SUM(数量04) AS 数量04 "
                        xSql = xSql & "            , SUM(数量05) AS 数量05 "
                        xSql = xSql & "            , SUM(数量06) AS 数量06 "
                        xSql = xSql & "            , SUM(数量07) AS 数量07 "
                        xSql = xSql & "            , SUM(数量08) AS 数量08 "
                        xSql = xSql & "            , SUM(数量09) AS 数量09 "
                        xSql = xSql & "            , SUM(数量10) AS 数量10 "
                        xSql = xSql & "            , SUM(数量11) AS 数量11 "
                        xSql = xSql & "            , SUM(数量12) AS 数量12 "
                        xSql = xSql & "            , SUM(数量13) AS 数量13 "
                        xSql = xSql & "            , SUM(数量14) AS 数量14 "
                        xSql = xSql & "            , SUM(数量15) AS 数量15 "
                        xSql = xSql & "            , SUM(数量16) AS 数量16 "
                        xSql = xSql & "            , SUM(数量17) AS 数量17 "
                        xSql = xSql & "            , SUM(数量18) AS 数量18 "
                        xSql = xSql & "            , SUM(数量19) AS 数量19 "
                        xSql = xSql & "            , SUM(数量20) AS 数量20 "
                        xSql = xSql & "            , SUM(数量21) AS 数量21 "
                        xSql = xSql & "            , SUM(数量22) AS 数量22 "
                        xSql = xSql & "            , SUM(数量23) AS 数量23 "
                        xSql = xSql & "            , SUM(数量24) AS 数量24 "
                        xSql = xSql & "            , SUM(数量25) AS 数量25 "
                        xSql = xSql & "            , SUM(数量26) AS 数量26 "
                        xSql = xSql & "            , SUM(数量27) AS 数量27 "
                        xSql = xSql & "            , SUM(数量28) AS 数量28 "
                        xSql = xSql & "            , SUM(数量29) AS 数量29 "
                        xSql = xSql & "            , SUM(数量30) AS 数量30 "
                        xSql = xSql & "            , SUM(数量31) AS 数量31 "
                        xSql = xSql & "        FROM "
                        xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F  "
                        xSql = xSql & "        WHERE "
                        xSql = xSql & "            表示内容CD IN (2,8)"
                        xSql = xSql & "        GROUP BY "
                        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
                        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
                        xSql = xSql & "            , 企業CD "
                        xSql = xSql & "            , 企業食材CD "
                        xSql = xSql & "            , 在庫年月 "
                        xSql = xSql & "    ) AS TMP_在庫翌月"
                    Else
                        xSql = xSql & "    LEFT JOIN G_物流ｾﾝﾀｰ在庫F AS TMP_在庫翌月 "
                    End If
                    xSql = xSql & "        ON TMP_在庫翌月.物流ｾﾝﾀｰ仕入先CD = WH_物流センター用発注入力.物流ｾﾝﾀｰ仕入先CD  "
                    xSql = xSql & "        AND TMP_在庫翌月.物流ｾﾝﾀｰCD= WH_物流センター用発注入力.物流ｾﾝﾀｰCD  "
                    xSql = xSql & "        AND TMP_在庫翌月.企業CD= WH_物流センター用発注入力.企業CD "
                    xSql = xSql & "        AND TMP_在庫翌月.企業食材CD = WH_物流センター用発注入力.食材CD "
                    xSql = xSql & "        AND TMP_在庫翌月.在庫年月 = ? "
                    Call xParameterList.AddVarchar(Left(xTempDate,7), 7)                    '在庫年月
                    Select Case xIdx_Sql
                    Case 2
                        '表示区分 = 2(入荷数)の場合、表示内容CDは指定済み
                    Case 8
                        '表示区分 = 8(実在庫数)の場合
                        xSql = xSql & "        AND TMP_在庫翌月.表示内容CD = 5 "
                    Case Else
                        xSql = xSql & "        AND TMP_在庫翌月.表示内容CD = ? "
                        Call xParameterList.AddNumeric(xIdx_Sql,2,0)                            '表示内容CD
                    End Select
                End If
            Else
                '表示区分 = 5((伝なし移動数))の場合
                xSql = xSql & "    LEFT JOIN ( "
                xSql = xSql & "        SELECT "
                xSql = xSql & "            G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD "
                xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD "
                xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.企業CD "
                xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.企業食材CD "
                For xIdx_Day = 0 To apDisplayPeriodCoveredDayCount
                    xTempDate = cfFormatDateYMD(DateAdd("d",xIdx_Day,apdateDisplayPeriodCoveredFrom))
                    xSql = xSql & "            , SUM(CASE G_物流ｾﾝﾀｰ在庫入力F.対象年月日 WHEN '" & xTempDate & "' THEN G_物流ｾﾝﾀｰ在庫入力F.数量 ELSE NULL END) AS 数量" & xIdx_Day
                Next
                xSql = xSql & "        FROM "
                xSql = xSql & "            G_物流ｾﾝﾀｰ在庫入力F "
                xSql = xSql & "        WHERE "
                xSql = xSql & "            G_物流ｾﾝﾀｰ在庫入力F.企業CD = ? "
                xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = 4 "
                xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = 1 "
                xSql = xSql & "            AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 BETWEEN ? AND ? "
                xSql = xSql & "        GROUP BY "
                xSql = xSql & "            G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD "
                xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD "
                xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.企業CD "
                xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.企業食材CD "
                xSql = xSql & "    ) AS TMP_伝なし移動数 "
                xSql = xSql & "        ON TMP_伝なし移動数.物流ｾﾝﾀｰ仕入先CD = WH_物流センター用発注入力.物流ｾﾝﾀｰ仕入先CD "
                xSql = xSql & "        AND TMP_伝なし移動数.物流ｾﾝﾀｰCD= WH_物流センター用発注入力.物流ｾﾝﾀｰCD  "
                xSql = xSql & "        AND TMP_伝なし移動数.企業CD= WH_物流センター用発注入力.企業CD "
                xSql = xSql & "        AND TMP_伝なし移動数.企業食材CD = WH_物流センター用発注入力.食材CD "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD
                Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredFrom,10)   '対象年月日From
                Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredTo,10)     '対象年月日To
            End If

            xSql = xSql & "WHERE "
            xSql = xSql & "    WH_物流センター用発注入力.SESSIONID = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.作成日時 = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.サーバー名 = ? "
            xSql = xSql & "    AND WH_物流センター用発注入力.表示区分 = ? "

            Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                     '作成日時
            Call xParameterList.AddVarchar(apServerName, 20)                            'サーバー名
            Call xParameterList.AddInteger(xIdx_Sql)                                    '表示区分

            Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_InventoryData:1:" & xIdx_Sql)
            Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afUpdateWork_InventoryData:1:" & xIdx_Sql,xSql,xParameterList)
            'UPDATE実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_InventoryData:1:" & xIdx_Sql & "(kensakuLoad_meisai.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                afUpdateWork_InventoryData = False
                If xDBResult.IsSystemRetryPossible() Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
            End Select
        End If
    Next


    If Not afIsInputMethod_LogisticsCenter() Then
        '入力方法 = 食材単位の場合
        '・伝なし出荷データ(表示区分=4)から移動出庫分を差し引く（伝なし出庫データ）
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE WH_物流センター用発注入力  "
        xSql = xSql & "SET "
        For xIdx_Day = 0 To apDisplayPeriodCoveredDayCount
            If xIdx_Day Then
                xSql = xSql & ","
            End If
            xUpdateContent = "WH_物流センター用発注入力.発注量" & xIdx_Day & " - ISNULL(TMP_伝なし移動数.発注量" & xIdx_Day & ",0)"
            xSql = xSql & "    WH_物流センター用発注入力.発注量" & xIdx_Day & " = " & xUpdateContent
        Next
        xSql = xSql & " FROM "
        xSql = xSql & "    WH_物流センター用発注入力  "
        xSql = xSql & "    LEFT JOIN WH_物流センター用発注入力 AS TMP_伝なし移動数  "
        xSql = xSql & "        ON TMP_伝なし移動数.SESSIONID = WH_物流センター用発注入力.SESSIONID  "
        xSql = xSql & "        AND TMP_伝なし移動数.作成日時 = WH_物流センター用発注入力.作成日時  "
        xSql = xSql & "        AND TMP_伝なし移動数.サーバー名 = WH_物流センター用発注入力.サーバー名  "
        xSql = xSql & "        AND TMP_伝なし移動数.企業CD = WH_物流センター用発注入力.企業CD  "
        xSql = xSql & "        AND TMP_伝なし移動数.店舗CD = WH_物流センター用発注入力.店舗CD  "
        xSql = xSql & "        AND TMP_伝なし移動数.部門CD = WH_物流センター用発注入力.部門CD  "
        xSql = xSql & "        AND TMP_伝なし移動数.食材CD = WH_物流センター用発注入力.食材CD  "
        xSql = xSql & "        AND TMP_伝なし移動数.表示区分 = 5 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_物流センター用発注入力.SESSIONID = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.作成日時 = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.サーバー名 = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.表示区分 = 4 "

        Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                     '作成日時
        Call xParameterList.AddVarchar(apServerName, 20)                            'サーバー名

        Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_InventoryData:2")
        Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afUpdateWork_InventoryData:2",xSql,xParameterList)
        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_InventoryData:2(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            afUpdateWork_InventoryData = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
    End If

    '理論在庫数データ(表示区分 = 6)
    '・発注数を加算する
    '・システム日付～表示期間To日は平均出荷数で計算
    '  ※出荷データが存在する場合考慮が必要（理論在庫数＋出荷数－平均出荷数）、画面上は平均出荷数で減算されているようになる。
    '  ※G_物流ｾﾝﾀｰ在庫Fの表示内容CD=6(理論在庫数)のデータは出荷数が加味されたデータなので
    '    平均出荷数で計算しないシステム日付未満の日付は発注量を加算するだけで良い(出荷数の計算は不要)

    '理論在庫数に発注数加算用
    Dim xIdx
    Dim xDBResult_SearchResult
    Const CON_IDX_ORDERCOUNT_START = 3
    Const CON_IDX_ACTUALINVENTORYCOUNT_START = 31

    'パラメータをクリア
    xParameterList.Clear()
    '検索結果を取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      TEMP_発注数.店舗CD "
    xSql = xSql & "    , TEMP_発注数.部門CD "
    xSql = xSql & "    , TEMP_発注数.食材CD "
    xSql = xSql & "    , TEMP_発注数.発注量0 "
    xSql = xSql & "    , TEMP_発注数.発注量1 "
    xSql = xSql & "    , TEMP_発注数.発注量2 "
    xSql = xSql & "    , TEMP_発注数.発注量3 "
    xSql = xSql & "    , TEMP_発注数.発注量4 "
    xSql = xSql & "    , TEMP_発注数.発注量5 "
    xSql = xSql & "    , TEMP_発注数.発注量6 "
    xSql = xSql & "    , TEMP_発注数.発注量7 "
    xSql = xSql & "    , TEMP_発注数.発注量8 "
    xSql = xSql & "    , TEMP_発注数.発注量9 "
    xSql = xSql & "    , TEMP_発注数.発注量10 "
    xSql = xSql & "    , TEMP_発注数.発注量11 "
    xSql = xSql & "    , TEMP_発注数.発注量12 "
    xSql = xSql & "    , TEMP_発注数.発注量13 "
    xSql = xSql & "    , TEMP_発注数.発注量14 "
    xSql = xSql & "    , TEMP_発注数.発注量15 "
    xSql = xSql & "    , TEMP_発注数.発注量16 "
    xSql = xSql & "    , TEMP_発注数.発注量17 "
    xSql = xSql & "    , TEMP_発注数.発注量18 "
    xSql = xSql & "    , TEMP_発注数.発注量19 "
    xSql = xSql & "    , TEMP_発注数.発注量20 "
    xSql = xSql & "    , TEMP_発注数.発注量21 "
    xSql = xSql & "    , TEMP_発注数.発注量22 "
    xSql = xSql & "    , TEMP_発注数.発注量23 "
    xSql = xSql & "    , TEMP_発注数.発注量24 "
    xSql = xSql & "    , TEMP_発注数.発注量25 "
    xSql = xSql & "    , TEMP_発注数.発注量26 "
    xSql = xSql & "    , TEMP_発注数.発注量27  "
    xSql = xSql & "    , TEMP_実在庫数.発注量0 "
    xSql = xSql & "    , TEMP_実在庫数.発注量1 "
    xSql = xSql & "    , TEMP_実在庫数.発注量2 "
    xSql = xSql & "    , TEMP_実在庫数.発注量3 "
    xSql = xSql & "    , TEMP_実在庫数.発注量4 "
    xSql = xSql & "    , TEMP_実在庫数.発注量5 "
    xSql = xSql & "    , TEMP_実在庫数.発注量6 "
    xSql = xSql & "    , TEMP_実在庫数.発注量7 "
    xSql = xSql & "    , TEMP_実在庫数.発注量8 "
    xSql = xSql & "    , TEMP_実在庫数.発注量9 "
    xSql = xSql & "    , TEMP_実在庫数.発注量10 "
    xSql = xSql & "    , TEMP_実在庫数.発注量11 "
    xSql = xSql & "    , TEMP_実在庫数.発注量12 "
    xSql = xSql & "    , TEMP_実在庫数.発注量13 "
    xSql = xSql & "    , TEMP_実在庫数.発注量14 "
    xSql = xSql & "    , TEMP_実在庫数.発注量15 "
    xSql = xSql & "    , TEMP_実在庫数.発注量16 "
    xSql = xSql & "    , TEMP_実在庫数.発注量17 "
    xSql = xSql & "    , TEMP_実在庫数.発注量18 "
    xSql = xSql & "    , TEMP_実在庫数.発注量19 "
    xSql = xSql & "    , TEMP_実在庫数.発注量20 "
    xSql = xSql & "    , TEMP_実在庫数.発注量21 "
    xSql = xSql & "    , TEMP_実在庫数.発注量22 "
    xSql = xSql & "    , TEMP_実在庫数.発注量23 "
    xSql = xSql & "    , TEMP_実在庫数.発注量24 "
    xSql = xSql & "    , TEMP_実在庫数.発注量25 "
    xSql = xSql & "    , TEMP_実在庫数.発注量26 "
    xSql = xSql & "    , TEMP_実在庫数.発注量27  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_物流センター用発注入力 AS TEMP_発注数  "
    xSql = xSql & "    LEFT JOIN WH_物流センター用発注入力 AS TEMP_実在庫数  "
    xSql = xSql & "        ON TEMP_実在庫数.SESSIONID = TEMP_発注数.SESSIONID  "
    xSql = xSql & "        AND TEMP_実在庫数.作成日時 = TEMP_発注数.作成日時  "
    xSql = xSql & "        AND TEMP_実在庫数.サーバー名 = TEMP_発注数.サーバー名  "
    xSql = xSql & "        AND TEMP_実在庫数.企業CD = TEMP_発注数.企業CD  "
    xSql = xSql & "        AND TEMP_実在庫数.店舗CD = TEMP_発注数.店舗CD  "
    xSql = xSql & "        AND TEMP_実在庫数.部門CD = TEMP_発注数.部門CD  "
    xSql = xSql & "        AND TEMP_実在庫数.食材CD = TEMP_発注数.食材CD  "
    xSql = xSql & "        AND TEMP_実在庫数.表示区分 = 8  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    TEMP_発注数.SESSIONID = ? "
    xSql = xSql & "    AND TEMP_発注数.作成日時 = ? "
    xSql = xSql & "    AND TEMP_発注数.サーバー名 = ? "
    xSql = xSql & "    AND TEMP_発注数.表示区分 = 7 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名
    
    Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_InventoryData:3")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afUpdateWork_InventoryData:3",xSql,xParameterList)
    Set xDBResult_SearchResult = cfSelectArrayData(xSql, xParameterList, "afUpdateWork_InventoryData:3(kensakuLoad_meisai.asp)")
    Select Case xDBResult_SearchResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult_SearchResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    '検索結果の食材数分ループで回す
    Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_InventoryData:4")
    For xIdx = 0 To xDBResult_SearchResult.RecordCnt - 1
        'パラメータをクリア
        xParameterList.Clear()

        xAddOrderCount = 0
        xAverageShipmentCountDays = 0
        xAddShipmentCount = ""

        xSql = ""
        xSql = xSql & "UPDATE WH_物流センター用発注入力  "
        xSql = xSql & "SET "

        '表示対象期間をループ
        For xIdx_Day = 0 To apDisplayPeriodCoveredDayCount

            xTempDate = cfFormatDateYMD(DateAdd("d",xIdx_Day,apdateDisplayPeriodCoveredFrom))
            If cfMonth(apdateDisplayPeriodCoveredFrom) = cfMonth(xTempDate) Then
                xTempStockTableName = "TMP_出庫数当月"
            Else
                xTempStockTableName = "TMP_出庫数翌月"
                xNextMonthFlg = True
            End If

            If IsNull(xDBResult_SearchResult.RecordTbl(CON_IDX_ORDERCOUNT_START+xIdx_Day, xIdx)) Then
                xAddOrderCount = xAddOrderCount + 0
            Else
                xAddOrderCount = xAddOrderCount + xDBResult_SearchResult.RecordTbl(CON_IDX_ORDERCOUNT_START+xIdx_Day, xIdx)
            End If
            If cfFormatDateYMD(Now()) <= xTempDate Then
                'システム日付以降の場合
                xAverageShipmentCountDays = xAverageShipmentCountDays + 1
                xAddShipmentCount = xAddShipmentCount & " -ISNULL(" &  xTempStockTableName & ".数量" & cfDay(xTempDate) & ",0)"
                xUpdateContent = "WH_物流センター用発注入力.発注量" & xIdx_Day & "+ ? " & xAddShipmentCount & " - (ISNULL(WH_物流センター用発注入力.平均出荷数,0) * " & xAverageShipmentCountDays & ")"
                Call xParameterList.AddMoney(xAddOrderCount)   '加算する発注量
            Else
                'システム日付未満の場合
                xUpdateContent = "WH_物流センター用発注入力.発注量" & xIdx_Day & "+ ? "
                Call xParameterList.AddMoney(xAddOrderCount)   '加算する発注量
            End If

            If xIdx_Day Then
                xSql = xSql & ","
            End If
            xSql = xSql & "    WH_物流センター用発注入力.発注量" & xIdx_Day & " = " & xUpdateContent
            If Not IsNull(xDBResult_SearchResult.RecordTbl(CON_IDX_ACTUALINVENTORYCOUNT_START+xIdx_Day, xIdx)) Then
                xAddOrderCount = 0
            End If
        Next

        xSql = xSql & " FROM "
        xSql = xSql & "    WH_物流センター用発注入力  "
        '営業所別に在庫データが存在するため集計
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
        xSql = xSql & "            , 企業CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & "            , 在庫年月 "
        xSql = xSql & "            , 表示内容CD "
        xSql = xSql & "            , SUM(数量01) AS 数量01  "
        xSql = xSql & "            , SUM(数量02) AS 数量02  "
        xSql = xSql & "            , SUM(数量03) AS 数量03  "
        xSql = xSql & "            , SUM(数量04) AS 数量04  "
        xSql = xSql & "            , SUM(数量05) AS 数量05  "
        xSql = xSql & "            , SUM(数量06) AS 数量06  "
        xSql = xSql & "            , SUM(数量07) AS 数量07  "
        xSql = xSql & "            , SUM(数量08) AS 数量08  "
        xSql = xSql & "            , SUM(数量09) AS 数量09  "
        xSql = xSql & "            , SUM(数量10) AS 数量10  "
        xSql = xSql & "            , SUM(数量11) AS 数量11  "
        xSql = xSql & "            , SUM(数量12) AS 数量12  "
        xSql = xSql & "            , SUM(数量13) AS 数量13  "
        xSql = xSql & "            , SUM(数量14) AS 数量14  "
        xSql = xSql & "            , SUM(数量15) AS 数量15  "
        xSql = xSql & "            , SUM(数量16) AS 数量16  "
        xSql = xSql & "            , SUM(数量17) AS 数量17  "
        xSql = xSql & "            , SUM(数量18) AS 数量18  "
        xSql = xSql & "            , SUM(数量19) AS 数量19  "
        xSql = xSql & "            , SUM(数量20) AS 数量20  "
        xSql = xSql & "            , SUM(数量21) AS 数量21  "
        xSql = xSql & "            , SUM(数量22) AS 数量22  "
        xSql = xSql & "            , SUM(数量23) AS 数量23  "
        xSql = xSql & "            , SUM(数量24) AS 数量24  "
        xSql = xSql & "            , SUM(数量25) AS 数量25  "
        xSql = xSql & "            , SUM(数量26) AS 数量26  "
        xSql = xSql & "            , SUM(数量27) AS 数量27  "
        xSql = xSql & "            , SUM(数量28) AS 数量28  "
        xSql = xSql & "            , SUM(数量29) AS 数量29  "
        xSql = xSql & "            , SUM(数量30) AS 数量30  "
        xSql = xSql & "            , SUM(数量31) AS 数量31  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F  "
        xSql = xSql & "        GROUP BY "
        xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
        xSql = xSql & "            , 物流ｾﾝﾀｰCD "
        xSql = xSql & "            , 企業CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & "            , 在庫年月 "
        xSql = xSql & "            , 表示内容CD "
        xSql = xSql & "    ) AS TMP_出庫数当月 "
        xSql = xSql & "        ON TMP_出庫数当月.物流ｾﾝﾀｰ仕入先CD = WH_物流センター用発注入力.物流ｾﾝﾀｰ仕入先CD  "
        xSql = xSql & "        AND TMP_出庫数当月.物流ｾﾝﾀｰCD= WH_物流センター用発注入力.物流ｾﾝﾀｰCD  "
        xSql = xSql & "        AND TMP_出庫数当月.企業CD= WH_物流センター用発注入力.企業CD "
        xSql = xSql & "        AND TMP_出庫数当月.企業食材CD = WH_物流センター用発注入力.食材CD "
        xSql = xSql & "        AND TMP_出庫数当月.在庫年月 = ? "
        xSql = xSql & "        AND TMP_出庫数当月.表示内容CD = 3 "
        Call xParameterList.AddVarchar(Left(apdateDisplayPeriodCoveredFrom,7), 7)   '在庫年月
        If xNextMonthFlg Then
            '営業所別に在庫データが存在するため集計
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
            xSql = xSql & "            , 物流ｾﾝﾀｰCD "
            xSql = xSql & "            , 企業CD "
            xSql = xSql & "            , 企業食材CD "
            xSql = xSql & "            , 在庫年月 "
            xSql = xSql & "            , 表示内容CD "
            xSql = xSql & "            , SUM(数量01) AS 数量01  "
            xSql = xSql & "            , SUM(数量02) AS 数量02  "
            xSql = xSql & "            , SUM(数量03) AS 数量03  "
            xSql = xSql & "            , SUM(数量04) AS 数量04  "
            xSql = xSql & "            , SUM(数量05) AS 数量05  "
            xSql = xSql & "            , SUM(数量06) AS 数量06  "
            xSql = xSql & "            , SUM(数量07) AS 数量07  "
            xSql = xSql & "            , SUM(数量08) AS 数量08  "
            xSql = xSql & "            , SUM(数量09) AS 数量09  "
            xSql = xSql & "            , SUM(数量10) AS 数量10  "
            xSql = xSql & "            , SUM(数量11) AS 数量11  "
            xSql = xSql & "            , SUM(数量12) AS 数量12  "
            xSql = xSql & "            , SUM(数量13) AS 数量13  "
            xSql = xSql & "            , SUM(数量14) AS 数量14  "
            xSql = xSql & "            , SUM(数量15) AS 数量15  "
            xSql = xSql & "            , SUM(数量16) AS 数量16  "
            xSql = xSql & "            , SUM(数量17) AS 数量17  "
            xSql = xSql & "            , SUM(数量18) AS 数量18  "
            xSql = xSql & "            , SUM(数量19) AS 数量19  "
            xSql = xSql & "            , SUM(数量20) AS 数量20  "
            xSql = xSql & "            , SUM(数量21) AS 数量21  "
            xSql = xSql & "            , SUM(数量22) AS 数量22  "
            xSql = xSql & "            , SUM(数量23) AS 数量23  "
            xSql = xSql & "            , SUM(数量24) AS 数量24  "
            xSql = xSql & "            , SUM(数量25) AS 数量25  "
            xSql = xSql & "            , SUM(数量26) AS 数量26  "
            xSql = xSql & "            , SUM(数量27) AS 数量27  "
            xSql = xSql & "            , SUM(数量28) AS 数量28  "
            xSql = xSql & "            , SUM(数量29) AS 数量29  "
            xSql = xSql & "            , SUM(数量30) AS 数量30  "
            xSql = xSql & "            , SUM(数量31) AS 数量31  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            G_物流ｾﾝﾀｰ在庫F  "
            xSql = xSql & "        GROUP BY "
            xSql = xSql & "            物流ｾﾝﾀｰ仕入先CD "
            xSql = xSql & "            , 物流ｾﾝﾀｰCD "
            xSql = xSql & "            , 企業CD "
            xSql = xSql & "            , 企業食材CD "
            xSql = xSql & "            , 在庫年月 "
            xSql = xSql & "            , 表示内容CD "
            xSql = xSql & "    ) AS TMP_出庫数翌月 "
            xSql = xSql & "        ON TMP_出庫数翌月.物流ｾﾝﾀｰ仕入先CD = WH_物流センター用発注入力.物流ｾﾝﾀｰ仕入先CD  "
            xSql = xSql & "        AND TMP_出庫数翌月.物流ｾﾝﾀｰCD= WH_物流センター用発注入力.物流ｾﾝﾀｰCD  "
            xSql = xSql & "        AND TMP_出庫数翌月.企業CD= WH_物流センター用発注入力.企業CD "
            xSql = xSql & "        AND TMP_出庫数翌月.企業食材CD = WH_物流センター用発注入力.食材CD "
            xSql = xSql & "        AND TMP_出庫数翌月.在庫年月 = ? "
            xSql = xSql & "        AND TMP_出庫数翌月.表示内容CD = 3 "
            Call xParameterList.AddVarchar(Left(xTempDate,7), 7)                    '在庫年月
        End If
        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_物流センター用発注入力.SESSIONID = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.作成日時 = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.サーバー名 = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.企業CD = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.店舗CD = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.部門CD = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.食材CD = ? "
        xSql = xSql & "    AND WH_物流センター用発注入力.表示区分 = 6 "
        xSql = xSql & ";"

        Call xParameterList.AddVarchar(Session.SessionID, 20)                           'SESSIONID
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                         '作成日時
        Call xParameterList.AddVarchar(apServerName, 20)                                'サーバー名
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                         '企業CD
        Call xParameterList.AddNumeric(xDBResult_SearchResult.RecordTbl(0, xIdx), 4, 0) '店舗CD
        Call xParameterList.AddNumeric(xDBResult_SearchResult.RecordTbl(1, xIdx), 4, 0) '部門CD
        Call xParameterList.AddVarchar(xDBResult_SearchResult.RecordTbl(2, xIdx), 13)   '食材CD

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afUpdateWork_InventoryData:4",xSql,xParameterList)
        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_InventoryData:4(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            afUpdateWork_InventoryData = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
    Next

    Set xParameterList = Nothing
    afUpdateWork_InventoryData = True
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afGetWorkDataList")
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetWorkDataList = False

    Set xParameterList = New ParameterList

    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WH_物流センター用発注入力] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ? "
    xSql = xSql & " AND [表示区分] = 7 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名
    
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afGetWorkDataList:1",xSql,xParameterList)
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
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
        
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    For xIdx = 1 To 7

        xParameterList.Clear()
    
        'SQL文(表示用リスト取得)
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "    *  "
        xSql = xSql & "FROM "
        xSql = xSql & "    (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "            [食材CD] + '<br>' "
        xSql = xSql & "                + [食材名] + CASE [規格]  "
        xSql = xSql & "                                WHEN '' THEN ''  "
        xSql = xSql & "                                ELSE '【' + [規格] + '】'  "
        xSql = xSql & "                             END + '<br>' "
        xSql = xSql & "                + '単価：' + CONVERT(VARCHAR, [単価]) + '<br>' "
        xSql = xSql & "                + '単価単位：' + [単価単位] + '<br>' "
        xSql = xSql & "                + '発注単位：' + [発注単位] + '(入数：' + CONVERT(VARCHAR, [入数]) + ')<br>' "
        xSql = xSql & "                + '発注勧告数：' + ISNULL(CONVERT(VARCHAR, [発注勧告数]),'') AS 食材情報"   '0
        xSql = xSql & "             , [店舗名] "        '1
        xSql = xSql & "             , [物流ｾﾝﾀｰ名] "
        xSql = xSql & "             , ISNULL([平均出荷数],0) AS 平均出荷数"
        xSql = xSql & "             , [発注勧告数] "
        xSql = xSql & "             , [発注量0] "       '5
        xSql = xSql & "             , [発注量1] "
        xSql = xSql & "             , [発注量2] "
        xSql = xSql & "             , [発注量3] "
        xSql = xSql & "             , [発注量4] "
        xSql = xSql & "             , [発注量5] "       '10
        xSql = xSql & "             , [発注量6] "       
        xSql = xSql & "             , [発注量7] "
        xSql = xSql & "             , [発注量8] "
        xSql = xSql & "             , [発注量9] "
        xSql = xSql & "             , [発注量10] "      '15
        xSql = xSql & "             , [発注量11] "      
        xSql = xSql & "             , [発注量12] "
        xSql = xSql & "             , [発注量13] "
        xSql = xSql & "             , [発注量14] "
        xSql = xSql & "             , [発注量15] "      '20
        xSql = xSql & "             , [発注量16] "      
        xSql = xSql & "             , [発注量17] "
        xSql = xSql & "             , [発注量18] "
        xSql = xSql & "             , [発注量19] "
        xSql = xSql & "             , [発注量20] "      '25
        xSql = xSql & "             , [発注量21] "      
        xSql = xSql & "             , [発注量22] "
        xSql = xSql & "             , [発注量23] "
        xSql = xSql & "             , [発注量24] "
        xSql = xSql & "             , [発注量25] "      '30
        xSql = xSql & "             , [発注量26] "      
        xSql = xSql & "             , [発注量27] "
        xSql = xSql & "             , [納品日0] "
        xSql = xSql & "             , [納品日1] "
        xSql = xSql & "             , [納品日2] "       '35
        xSql = xSql & "             , [納品日3] "       
        xSql = xSql & "             , [納品日4] "
        xSql = xSql & "             , [納品日5] "
        xSql = xSql & "             , [納品日6] "
        xSql = xSql & "             , [納品日7] "       '40
        xSql = xSql & "             , [納品日8] "       
        xSql = xSql & "             , [納品日9] "
        xSql = xSql & "             , [納品日10] "
        xSql = xSql & "             , [納品日11] "
        xSql = xSql & "             , [納品日12] "      '45
        xSql = xSql & "             , [納品日13] "      
        xSql = xSql & "             , [納品日14] "
        xSql = xSql & "             , [納品日15] "
        xSql = xSql & "             , [納品日16] "
        xSql = xSql & "             , [納品日17] "      '50
        xSql = xSql & "             , [納品日18] "      
        xSql = xSql & "             , [納品日19] "
        xSql = xSql & "             , [納品日20] "
        xSql = xSql & "             , [納品日21] "
        xSql = xSql & "             , [納品日22] "      '55
        xSql = xSql & "             , [納品日23] "      
        xSql = xSql & "             , [納品日24] "
        xSql = xSql & "             , [納品日25] "
        xSql = xSql & "             , [納品日26] "
        xSql = xSql & "             , [納品日27] "      '60
        xSql = xSql & "             , [店舗CD] "
        xSql = xSql & "             , [部門CD] "
        xSql = xSql & "             , [食材CD] "
        xSql = xSql & "             , [単価] "
        xSql = xSql & "             , [食材名] + CASE [規格]  "
        xSql = xSql & "                             WHEN '' THEN ''  "
        xSql = xSql & "                             ELSE '【' + [規格] + '】'  "
        xSql = xSql & "                          END AS 食材名"  '65
        xSql = xSql & "             , [単価単位] "
        xSql = xSql & "             , [発注単位] "
        xSql = xSql & "             , [入数] "
        xSql = xSql & "             , [物流ｾﾝﾀｰCD] "
        xSql = xSql & "             , [仕入先CD] "      '70
        xSql = xSql & "             , [物流ｾﾝﾀｰ仕入先CD] "
        xSql = xSql & "             , ROW_NUMBER() OVER (ORDER BY "
        If afIsInputMethod_LogisticsCenter() Then
            '入力方法：物流センター単位を指定の場合
            xSql = xSql & "    [物流ｾﾝﾀｰCD] "
            Select Case aplngDisplayOrder   '表示順
            Case P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode   '仕入先、大分類、食材CD順
                xSql = xSql & "    , [仕入先CD] "
                xSql = xSql & "    , [大分類CD] "
            Case P_CON_DISPLAY_ORDER_largeclassification_ingredientscode            '大分類、食材CD順
                xSql = xSql & "    , [大分類CD] "
            Case P_CON_DISPLAY_ORDER_ingredientscode                                '食材CD順
            End Select
            xSql = xSql & "    , [食材CD] "
        Else
            '入力方法：食材単位を指定の場合
            Select Case aplngDisplayOrder   '表示順
            Case P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode   '仕入先、大分類、食材CD順
                xSql = xSql & "    [仕入先CD] "
                xSql = xSql & "    , [大分類CD] "
                xSql = xSql & "    , [食材CD] "
            Case P_CON_DISPLAY_ORDER_largeclassification_ingredientscode            '大分類、食材CD順
                xSql = xSql & "    [大分類CD] "
                xSql = xSql & "    , [食材CD] "
            Case P_CON_DISPLAY_ORDER_ingredientscode                                '食材CD順
                xSql = xSql & "    [食材CD] "
            End Select
            xSql = xSql & "    , [物流ｾﾝﾀｰCD] "
        End If
        xSql = xSql & "             ) AS 行番号 "       '72

        xSql = xSql & "        FROM "
        xSql = xSql & "            WH_物流センター用発注入力 "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            SESSIONID = ? "
        xSql = xSql & "            AND [作成日時] = ? "
        xSql = xSql & "            AND [サーバー名] = ? "
        xSql = xSql & "            AND [表示区分] = ? "
        xSql = xSql & "    ) TEMP  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    行番号 BETWEEN ? AND ? "
        xSql = xSql & "ORDER BY "
        xSql = xSql & "   行番号 "

        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
        Call xParameterList.AddVarchar(apServerName, 20)        'サーバー名
        Call xParameterList.AddNumeric(xIdx, 1, 0)              '表示区分
        Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号From
        Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号To

        Select Case xIdx
        Case 1  '入荷予定数
            If Not afGetWorkDataList_Sub(xSql, xParameterList,apMeisaiDBResult_ScheduledReceiveCount) Then
                Set xParameterList = Nothing
                Exit Function
            End If
        Case 2  '入荷数
            If Not afGetWorkDataList_Sub(xSql, xParameterList,apMeisaiDBResult_ReceiveCount) Then
                Set xParameterList = Nothing
                Exit Function
            End If
        Case 3  '出荷数
            If Not afGetWorkDataList_Sub(xSql, xParameterList,apMeisaiDBResult_ShipmentCount) Then
                Set xParameterList = Nothing
                Exit Function
            End If
        Case 4  '伝なし出庫数
            If Not afGetWorkDataList_Sub(xSql, xParameterList,apMeisaiDBResult_WithoutSlipShipmentCount) Then
                Set xParameterList = Nothing
                Exit Function
            End If
        Case 5  '伝なし移動数
            If Not afGetWorkDataList_Sub(xSql, xParameterList,apMeisaiDBResult_WithoutSlipMoveCount) Then
                Set xParameterList = Nothing
                Exit Function
            End If
        Case 6  '理論在庫数
            If Not afGetWorkDataList_Sub(xSql, xParameterList,apMeisaiDBResult_TheoryStockCount) Then
                Set xParameterList = Nothing
                Exit Function
            End If
        Case 7  '発注数
            If Not afGetWorkDataList_Sub(xSql, xParameterList,apMeisaiDBResult) Then
                Set xParameterList = Nothing
                Exit Function
            End If
        End Select
    Next

    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Function afGetWorkDataList_Sub(ByVal xSql,ByVal xParameterList,ByRef rMeisaiDBResult)
'************************************************************************
'*  関数名      : Sub afGetWorkDataList_Sub()
'*  機能概要    : 明細表示用データを取得 サブ処理
'*  引数        : xSql：sql文
'*              : xParameterList：パラメータ
'*              : rMeisaiDBResult：表示区分毎のDBResult
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    afGetWorkDataList_Sub = False

    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afGetWorkDataList_Sub",xSql,xParameterList)
    Set rMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(afGetWorkDataList_Sub.asp)")
    Select Case rMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If rMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    afGetWorkDataList_Sub = True
End Function

Function afGetWeekDayColorList()
'************************************************************************
'*  関数名      : Function afGetWeekDayColorList
'*  機能概要    : 曜日背景色用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "afGetWeekDayColorList")
    Dim xSql
    Dim xParameterList
    
    afGetWeekDayColorList = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CASE Z_年月日.年月日 WHEN ? THEN 'ReferenceDate_BackgroundColor' ELSE "
    xSql = xSql & "         CASE (  "
    xSql = xSql & "               SELECT "
    xSql = xSql & "                     COUNT(M_祝祭日.年月日)  "
    xSql = xSql & "               FROM M_祝祭日  "
    xSql = xSql & "               WHERE "
    xSql = xSql & "                   M_祝祭日.年月日 = Z_年月日.年月日 "
    xSql = xSql & "              )  "
    xSql = xSql & "           WHEN 1 THEN 'Holiday_BackgroundColor' "
    xSql = xSql & "           ELSE CASE LEFT (DATENAME(WEEKDAY, Z_年月日.年月日), 1) "
    xSql = xSql & "                    WHEN '土' THEN 'Saturday_BackgroundColor' "
    xSql = xSql & "                    WHEN '日' THEN 'Holiday_BackgroundColor' "
    xSql = xSql & "                    ELSE '' "
    xSql = xSql & "                END  "
    xSql = xSql & "         END "
    xSql = xSql & "      END 曜日背景色区分  "
    xSql = xSql & "FROM Z_年月日  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    Z_年月日.年月日 BETWEEN ? AND ? "

	Call xParameterList.AddVarchar(apdateReferenceDate, 10)             '基準日
	Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredFrom, 10)  '表示対象期間(From)
	Call xParameterList.AddVarchar(apdateDisplayPeriodCoveredTo, 10)    '表示対象期間(To)
    
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "  afGetWeekDayColorList",xSql,xParameterList)
    Set apWeekDayColorDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWeekDayColorList(kensakuLoad_meisai.asp)")
    Select Case apWeekDayColorDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWeekDayColorDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWeekDayColorList = True
    
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "asCreateHtml_MeisaiSearch")
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
        <table>
            <tr>
                <td class="SearchConditionDisplay_td">
                    【発注想定日】<% cwStr(apdateOrderingAssumedDate) & "(" & WeekdayName(WeekDay(apdateOrderingAssumedDate), True) & ")" %>
                </td>
                <td class="SearchConditionDisplay_td">
                    【基準日】<% cwStr(apdateReferenceDate) & "(" & WeekdayName(WeekDay(apdateReferenceDate), True) & ")" %>
                </td>
                <td class="SearchConditionDisplay_td">
                    <img src="<% cwStr(G_CON_IMG_BTN_COLOR_DISCRIPTION) %>" alt="色説明" title="色説明" name="imgColorDescription" class="img_button" />
                </td>
            </tr>
        </table>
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
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "asCreateHtml_MeisaiSearch_Result")
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx                'ループ用インデックス
    Dim xTempLogisticsCenter'物流センター名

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

    '入力方法が物流センター単位の場合、明細ヘッダ部の上に物流センター名を表示
    If afIsInputMethod_LogisticsCenter() Then
        xTempLogisticsCenter = "【物流センター】" & apstrLogisticsCenterText
    End If

%>
<table id="tblPageButtons">
<tr>
    <td width="270px" class="SearchConditionDisplay_td">
        <% cwStr(xTempLogisticsCenter) %>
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
<%
    If apMeisaiDBResult.RecordCnt > 0 Then
        '固定エリア生成
        Call asCreateHtml_MeisaiFixedArea()

        'スクロールエリア生成
        Call asCreateHtml_MeisaiScrollArea()

        If Not afIsInputMethod_LogisticsCenter() Then
            '入力方法 = 食材単位の場合、食材情報用テーブル生成
            Call asCreateHtml_MeisaiIngredientsInformationTable()%>
      <%End If
    End If%>
<input type="hidden" id="hidMeisaiSearchResult"                         value="0" />
<input type="hidden" id="strWorkCreateDate"                             value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"                                  value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"                                value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"                                    value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />

<input type="hidden" id="lngOldKigyoCd"                                 value="<% cwStr(aplngOldKigyoCd) %>"/>                                                  <% '発注想定日 %>
<input type="hidden" id="dateOrderingAssumedDate"                       value="<% cwStr(apdateOrderingAssumedDate) %>"/>                                        <% '発注想定日 %>
<input type="hidden" id="dateDisplayPeriodCoveredFrom"                  value="<% cwStr(apdateDisplayPeriodCoveredFrom) %>"/>                                   <% '表示対象期間From %>
<input type="hidden" id="hidDisplayPeriodCoveredTo"                     value="<% cwStr(apdateDisplayPeriodCoveredTo) %>"/>                                     <% '表示対象期間To %>
<input type="hidden" id="dateReferenceDate"                             value="<% cwStr(apdateReferenceDate) %>"/>                                              <% '基準日 %>
<input type="hidden" id="lngReferenceDateIndex"                         value="<% cwStr(DateDiff("d",apdateDisplayPeriodCoveredFrom,apdateReferenceDate)) %>"/> <% '基準日のインデックス %>
<input type="hidden" id="lngInputMethod"                                value="<% cwStr(aplngInputMethod) %>"/>                                                 <% '入力方法 %>
<input type="hidden" id="lngButsuryuCenter_thf420_text"                 value="<% cwStr(apstrLogisticsCenterText) %>"/>                                         <% '物流センター名 %>
<input type="hidden" id="lngDisplayOrder"                               value="<% cwStr(aplngDisplayOrder) %>"/>                                                <% '表示順 %>

<input type="hidden" id="idSearchResultSelectedLogisticsCenterCode"     value="<% cwStr(apstrLogisticsCenterValue) %>"/>                                        <% '選択物流センターCD %>
<input type="hidden" id="idSearchResultDisplayPeriodCoveredDayCount"    value="<% cwStr(apDisplayPeriodCoveredDayCount) %>"/>                                   <% '表示対象期間の日数 %>
<%
End Sub

Sub asCreateHtml_MeisaiFixedArea()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiFixedArea()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "asCreateHtml_MeisaiFixedArea")
    Const IDX_INGREDIENTSINFORMATION    = 0 '食材情報
    Const IDX_LOGISTICSCENTERNAME       = 2 '物流センター名
    Const CON_COLUMNCOUNT               = 5 '日付列以外の列数+1

    Dim xIdx
    Dim xTempFirstColumnTitle
    Dim xRowspan                            '1行辺りの項目数
    Dim xTempFirstColumnValue               '1列目の値
    Dim xIngredientsInformation             '食材情報(入力方法 = 食材単位の場合のみ使用)
    Dim xClassRowColor                      '行の背景色用クラス
    Dim xLastIngredientsInformation         '1行前の食材情報(入力方法 = 食材単位の場合のみ使用)

    If afIsInputMethod_LogisticsCenter() Then
        xTempFirstColumnTitle = "食材情報"
    Else
        xTempFirstColumnTitle = "物流センター"
    End If
%>
<table class="tbl_radius tbl_shadow tbl_border" id="idFixArea">
<%
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        If afIsInputMethod_LogisticsCenter() Then
            '入力方法 = 物流センター単位の場合
            xRowspan = 6    '1行辺りの項目数 = 6
            xTempFirstColumnValue = apMeisaiDBResult.RecordTbl(IDX_INGREDIENTSINFORMATION, xIdx)    '1列目の値 = 食材情報
        Else
            '入力方法 = 食材単位の場合
            xRowspan = 7    '1行辺りの項目数 = 7
            xTempFirstColumnValue = "<span id=idLogisticsCenterName_Y" & cfZeroFmt(xIdx,2) & ">" & apMeisaiDBResult.RecordTbl(IDX_LOGISTICSCENTERNAME, xIdx) & "</span>"    '1列目の値 = 物流センター名
            xIngredientsInformation = Replace(apMeisaiDBResult.RecordTbl(IDX_INGREDIENTSINFORMATION, xIdx),"<br>","　　")
        End If

        '背景色の設定
        If xIdx Mod 2 = 1 Then
            '偶数行の場合、偶数用背景色(水色)を設定
            xClassRowColor = "cell_field"
        Else
            '奇数行の場合、奇数用背景色(白)を設定
            xClassRowColor = "cell_field_odd"
        End If

        '指定行数毎にヘッダを出力する
        If xIdx mod P_CON_HEADER_DISPLAY_ROW_COUNT = 0 Then%>
            <tr>
                <td class="cell_header cell_center"><% cwStr(xTempFirstColumnTitle) %></td>
                <td class="cell_header cell_center" colspan="<% cwStr(afCalcDateColumnColspan) %>" >日付</td>
            </tr>
      <%End If

        If Not afIsInputMethod_LogisticsCenter() Then
            '入力方法 = 食材単位の場合’
            If xIngredientsInformation <> xLastIngredientsInformation Then
                '食材情報ブレイク時に食材情報の枠を出力する
                xLastIngredientsInformation = xIngredientsInformation%>
                <tr>
                    <td colspan="<% cwStr(CON_COLUMNCOUNT+apDisplayPeriodCoveredDayCount) %>">
                        　
                    </td>
                </tr>
          <%End If%>
      <%End If%>
        <tr>
            <%'1列目(食材情報 or 物流センター)%>
            <td class="<%cwStr(xClassRowColor)%> cell_left nowrap vertical_align_top" rowspan="<% cwStr(xRowspan) %>">
                <%=xTempFirstColumnValue%><% 'Because a tag is needed.
                '更新処理に必要な情報をhiddenで持つ
                Call asCreateHtmlInformationForUpdateWork(xIdx)%>
            </td>

            <td class="<%cwStr(xClassRowColor)%> cell_left nowrap" colspan="<% cwStr(afCalcDateColumnColspan) %>">
                <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_ScheduledReceiveCount')">
                    入荷予定数
                </span>
            </td>
        </tr>
        <tr>
            <td class="<%cwStr(xClassRowColor)%> cell_left nowrap" colspan="<% cwStr(afCalcDateColumnColspan) %>">
                <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_ReceiveCount')">
                    入荷数
                </span>
            </td>
        </tr>
        <tr>
            <td class="<%cwStr(xClassRowColor)%> cell_left nowrap" colspan="<% cwStr(afCalcDateColumnColspan) %>">
                <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_ShipmentCount')">
                    出荷数
                </span>
            </td>
        </tr>
        <% If afIsInputMethod_LogisticsCenter() Then %>
            <tr>
                <td class="<%cwStr(xClassRowColor)%> cell_left nowrap">
                    <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_WithoutSlipShipment')">
                        伝なし出荷
                    </span>
                </td>
            </tr>
        <% Else %>
            <tr>
                <td class="<%cwStr(xClassRowColor)%> cell_center" rowspan="2">
                    <span class="WithoutSlipFontColor">伝なし</span>
                </td>
                <td class="<%cwStr(xClassRowColor)%> cell_left nowrap">
                    <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_WithoutSlipShipmentCount')">
                        出庫数
                    </span>
                </td>
            </tr>
            <tr>
                <td class="<%cwStr(xClassRowColor)%> cell_left nowrap">
                    <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_WithoutSlipMoveCount')">
                        移動数
                    </span>
                </td>
            </tr>
        <% End If %>
        <tr>
            <td class="<%cwStr(xClassRowColor)%> cell_left nowrap" colspan="<% cwStr(afCalcDateColumnColspan) %>">
                <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_TheoryStockCount')">
                    理論在庫数
                </span>
            </td>
        </tr>
        <tr>
            <td class="<%cwStr(xClassRowColor)%> cell_left nowrap" colspan="<% cwStr(afCalcDateColumnColspan) %>">
                <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this, 'THF420_OrderCount')">
                    発注数
                </span>
            </td>
        </tr>

  <%Next%>
</table>
<%
End Sub

Sub asCreateHtml_MeisaiScrollArea()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiScrollArea()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "asCreateHtml_MeisaiScrollArea")
    Const IDX_INGREDIENTSINFORMATION    = 0 '食材情報
    Const IDX_ORDERINGSTORE             = 1 '発注店舗
    Const IDX_LOGISTICSCENTERNAME       = 2 '物流センター名
    Const IDX_ORDERCOUNT_START          = 5 '発注量0
    Const CON_COLUMNCOUNT               = 5 '日付列以外の列数+1

    Dim xIdx

    Dim xAddDays                            '日付加算用インデックス
    Dim xRowspan                            '1行辺りの項目数
    Dim xTempFirstColumnValue               '1列目の値
    Dim xColumn1Value                       '1列目の値
    Dim xIngredientsInformation             '食材情報(入力方法 = 食材単位の場合のみ使用)
    Dim xClassRowColor                      '行の背景色用クラス
    Dim xClassRowColor_AverageShipmentCount '平均出荷数の背景色用クラス
    Dim xClassRowColor_OrderRecommendation  '発注勧告の背景色用クラス
    Dim xLastIngredientsInformation         '1行前の食材情報(入力方法 = 食材単位の場合のみ使用)

%>
<table class="tbl_radius tbl_shadow tbl_border" id="idScrollArea">
<%
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        If afIsInputMethod_LogisticsCenter() Then
            '入力方法 = 物流センター単位の場合
            xRowspan = 6    '1行辺りの項目数 = 6
            xTempFirstColumnValue = apMeisaiDBResult.RecordTbl(IDX_INGREDIENTSINFORMATION, xIdx)    '1列目の値 = 食材情報
        Else
            '入力方法 = 食材単位の場合
            xRowspan = 7    '1行辺りの項目数 = 7
            xTempFirstColumnValue = "<span id=idLogisticsCenterName_Y" & cfZeroFmt(xIdx,2) & ">" & apMeisaiDBResult.RecordTbl(IDX_LOGISTICSCENTERNAME, xIdx) & "</span>"    '1列目の値 = 物流センター名
            xIngredientsInformation = Replace(apMeisaiDBResult.RecordTbl(IDX_INGREDIENTSINFORMATION, xIdx),"<br>","　　")
        End If

        '背景色の設定
        If xIdx Mod 2 = 1 Then
            '偶数行の場合、偶数用背景色(水色)を設定
            xClassRowColor = "cell_field"
        Else
            '奇数行の場合、奇数用背景色(白)を設定
            xClassRowColor = "cell_field_odd"
        End If

        '平均出荷数の背景色用クラスを初期化
        xClassRowColor_AverageShipmentCount = ""

        '指定行数毎にヘッダを出力する
        If xIdx mod P_CON_HEADER_DISPLAY_ROW_COUNT = 0 Then%>
            <tr>
                <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount %>
                    <% '表示対象期間Fromにインデックスを加算して表示日付を生成、背景色用に事前に取得したクラス名をセット %>
                    <td class="cell_header cell_center <% cwStr(apWeekDayColorDBResult.RecordTbl(0, xAddDays)) %>" ><%=afConversionHeaderDate(xAddDays) %></td> <% 'Because a tag is needed. %>
                <% Next %>
                <td class="cell_header cell_center" >発注店舗</td>
            </tr>
      <%End If%>

      <%If Not afIsInputMethod_LogisticsCenter() Then
            '入力方法 = 食材単位の場合’
            If xIngredientsInformation <> xLastIngredientsInformation Then
                '食材情報ブレイク時に食材情報の枠を出力する
                xLastIngredientsInformation = xIngredientsInformation%>
                <tr>
                    <td colspan="<% cwStr(CON_COLUMNCOUNT+apDisplayPeriodCoveredDayCount) %>">
                        　
                    </td>
                </tr>
          <%End If%>
      <%End If%>

<tr>
    <!--入荷予定数-->
    <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount %>
        <td class="<%cwStr(xClassRowColor)%> cell_right">
            <% cwStr(apMeisaiDBResult_ScheduledReceiveCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, xIdx)) %>
        </td>
    <% Next %>
    <%'発注店舗%>
    <td class="<%cwStr(xClassRowColor)%> cell_center nowrap vertical_align_top" rowspan="<% cwStr(xRowspan) %>">
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_ORDERINGSTORE, xIdx)) %>
    </td>
</tr>
<tr id="idReceiveCount_Y<%cwStr(cfZeroFmt(xIdx,2))%>">
    <!--入荷数-->
    <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount %>
        <td class="<%cwStr(xClassRowColor)%> cell_right">
            <% cwStr(apMeisaiDBResult_ReceiveCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, xIdx)) %>
        </td>
    <% Next %>
</tr>
<tr>
    <!--出荷数-->
    <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount
        '出荷数の背景色を設定
        Call asSetColor_ShipmentCount(xIdx,xAddDays,xClassRowColor_AverageShipmentCount)%>
        <td class="<%cwStr(xClassRowColor & xClassRowColor_AverageShipmentCount)%> cell_right">
            <% cwStr(apMeisaiDBResult_ShipmentCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, xIdx)) %>
        </td>
    <% Next %>
</tr>
<% If afIsInputMethod_LogisticsCenter() Then %>
    <tr>
        <!--伝なし出荷-->
        <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount %>
            <td class="<%cwStr(xClassRowColor)%> cell_right">
                <% cwStr(apMeisaiDBResult_WithoutSlipShipmentCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, xIdx)) %>
            </td>
        <% Next %>
    </tr>
<% Else %>
    <tr>
        <!--伝なし出庫数-->
        <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount %>
            <td class="<%cwStr(xClassRowColor)%> cell_right">
                <% cwStr(apMeisaiDBResult_WithoutSlipShipmentCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, xIdx)) %>
            </td>
        <% Next %>
    </tr>
    <tr>
        <!--伝なし移動数-->
        <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount %>
            <td class="<%cwStr(xClassRowColor)%> cell_right">
                <% Call asCreateHtmlWithoutSlipMoveCount(IDX_ORDERCOUNT_START + xAddDays,xIdx,xAddDays) %>
            </td>
        <% Next %>
    </tr>
<% End If %>
<tr id="idTheoryStockCount_Y<%cwStr(cfZeroFmt(xIdx,2))%>">
    <!--理論在庫数-->
    <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount
        '理論在庫数の背景色を設定
        Call asSetColor_TheoryStockCount(IDX_ORDERCOUNT_START + xAddDays,xIdx,xAddDays,4,xClassRowColor_OrderRecommendation)%>
        <td class="<%cwStr(xClassRowColor & xClassRowColor_OrderRecommendation)%> cell_right">
            <span id="idTheoryStockCount_X<%cwStr(cfZeroFmt(xAddDays,2))%>_Y<%cwStr(cfZeroFmt(xIdx,2))%>"><% cwStr(apMeisaiDBResult_TheoryStockCount.RecordTbl(IDX_ORDERCOUNT_START + xAddDays, xIdx)) %></span>
        </td>
    <% Next %>
</tr>
<tr>
    <!--発注数-->
    <% For xAddDays = 0 To apDisplayPeriodCoveredDayCount %>
        <td class="<%cwStr(xClassRowColor)%> cell_right">
            <% Call asCreateHtmlOrderCount(IDX_ORDERCOUNT_START + xAddDays,xIdx,xAddDays) %>
        </td>
    <% Next%>
</tr>
<%
    Next%>
</table>
<%
End Sub

Sub asCreateHtml_MeisaiIngredientsInformationTable()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiIngredientsInformationTable()
'*  機能概要    : 食材情報用テーブル明細HTMLを出力する
'*  引数        : 無し
'*  備考        : このテーブルを固定エリア、スクロールエリアの背面(z-index=0)に配置し、食材情報を固定エリア、スクロールエリアに跨って固定させる
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "asCreateHtml_MeisaiIngredientsInformationTable")
    Const IDX_INGREDIENTSINFORMATION    = 0 '食材情報

    Dim xIdx
    Dim xIngredientsInformation             '食材情報(入力方法 = 食材単位の場合のみ使用)
    Dim xLastIngredientsInformation         '1行前の食材情報(入力方法 = 食材単位の場合のみ使用)
%>
<table id="idIngredientsInformationTable">
<%
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        '指定行数毎にヘッダを出力する
        If xIdx mod P_CON_HEADER_DISPLAY_ROW_COUNT = 0 Then%>
            <tr>
                <td class="cell_field"></td>
            </tr>
      <%End If

        '食材情報を格納
        xIngredientsInformation = Replace(apMeisaiDBResult.RecordTbl(IDX_INGREDIENTSINFORMATION, xIdx),"<br>","　　")

        If xIngredientsInformation <> xLastIngredientsInformation Then
            '食材情報ブレイク時に食材情報を出力する
            xLastIngredientsInformation = xIngredientsInformation%>
            <tr class="IngredientsInformation">
                <td>
                    <% cwStr(xIngredientsInformation) %>
                </td>
            </tr>
      <%End If%>
        <tr>
            <td class="cell_field"></td>
        </tr>
        <tr>
            <td class="cell_field"></td>
        </tr>
        <tr>
            <td class="cell_field"></td>
        </tr>
        <tr>
            <td class="cell_field"></td>
        </tr>
        <tr>
            <td class="cell_field"></td>
        </tr>
        <tr>
            <td class="cell_field"></td>
        </tr>
        <tr>
            <td class="cell_field"></td>
        </tr>
  <%Next%>
</table>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("kensakuLoad_meisai.asp", "asCreateHtml_MeisaiSearch_Error")
    Dim xIdx
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Select Case aplngResultCode
    Case P_CON_RESULT_CODE_INGREDIENTSSETTING_CHECKERROR
%>
        <div class="forMessage" style="width:900px; text-align:center;">
            <table align='center'>
                <tr>
                    <td class="forMessage">
                        物流センターごとの発注店舗と食材で紐付けが複数となる設定があるため表示できません。<br />
                        （※【前提条件】　食材 ： 店舗 ＝ １ ： １）<br />
                        対象の食材情報は以下になります。食材仕入先設定画面より設定を変更してください。<br />
                    </td>
                </tr>
            </table>
            <br />
            <table class="tbl_radius tbl_shadow tbl_border" align='center'>
                <tr>
                    <td class="cell_header cell_center">
                        企業食材CD
                    </td>
                    <td class="cell_header cell_center">
                        企業食材名称
                    </td>
                </tr>
              <%For xIdx = 0 To apDBResult_MultipleStoreIngredients.RecordCnt-1%>
                <tr>
                    <td class="cell_field cell_left">
                        <% cwStr(apDBResult_MultipleStoreIngredients.RecordTbl(0, xIdx)) %>
                    </td>
                    <td class="cell_field cell_left">
                        <% cwStr(apDBResult_MultipleStoreIngredients.RecordTbl(1, xIdx)) %>
                    </td>
                </tr>
              <%Next%>
            </table>
        </div>
<%   End Select
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub

'************************************************************************
'*  関数名      : afConversionHeaderDate
'*  機能概要    : ヘッダー部の日付に変換
'*  引数        : vAddDate：表示対象期間Fromに加算する日数
'*  戻り値      : MM/DD<br>(曜日)
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Function afConversionHeaderDate(vAddDate)
    Dim xTempDate
    xTempDate = DateAdd("d",vAddDate,apdateDisplayPeriodCoveredFrom)    '表示対象期間 + インデックスの日付
    afConversionHeaderDate = Right(cfFormatDateYMD(xTempDate),5) & "<br>(" & WeekdayName(Weekday(xTempDate),True) & ")"
End Function

'************************************************************************
'*  関数名      : afCalcDateColumnColspan
'*  機能概要    : 日付列のcolspanの値を求める
'*  引数        : なし
'*  戻り値      : 日付列のcolspanの値
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Function afCalcDateColumnColspan()
    Dim xReturn
    xReturn = ""
    If Not afIsInputMethod_LogisticsCenter() Then
        xReturn = "2"
    End If
    afCalcDateColumnColspan = xReturn
End Function

'************************************************************************
'*  関数名      : afIsInputMethod_LogisticsCenter
'*  機能概要    : 入力方法が物流センター単位かを調べる
'*  引数        : なし
'*  戻り値      : True：物流センター単位、False：食材単位
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Function afIsInputMethod_LogisticsCenter()
    Dim xReturn
    xReturn = False
    If aplngInputMethod = P_CON_INPUT_METHOD_LOGISTICS_CENTER Then
        xReturn = True
    End If
    afIsInputMethod_LogisticsCenter = xReturn
End Function

'************************************************************************
'*  関数名      : asCreateHtmlWithoutSlipMoveCount
'*  機能概要    : 移動数セルの中のHtmlを作成する
'*  引数        : vIdx_X：横(表示対象期間)のインデックス
'*              : vIdx_Y：縦(行)のインデックス
'*              : vAddDays：日付加算用インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asCreateHtmlWithoutSlipMoveCount(ByVal vIdx_X,ByVal vIdx_Y,ByVal vAddDays)
    Dim xValue
    Dim xId_img
    Dim xId_span
    xValue = apMeisaiDBResult_WithoutSlipMoveCount.RecordTbl(vIdx_X, vIdx_Y)
    xId_img = "idWithoutSlipMoveCountImg_X" & cfZeroFmt(vAddDays,2) & "_Y" & cfZeroFmt(vIdx_Y,2)
    xId_span = "idWithoutSlipMoveCount_X" & cfZeroFmt(vAddDays,2) & "_Y" & cfZeroFmt(vIdx_Y,2)
    If IsNull(xValue) Then
        '表示対象データがない場合、画像表示%>
        <img id="<%cwStr(xId_img)%>"  class="DisplayStockMoveInputLayer img_button" src="<% cwStr(G_CON_IMG_ICON_INPUT) %>"/>
        <span id="<%cwStr(xId_span)%>" class="DisplayStockMoveInputLayer forLinkText nodisp"><%cwStr(xValue)%></span>
  <%Else
        '表示対象データがある場合、値をリンク表示%>
        <span id="<%cwStr(xId_span)%>" class="DisplayStockMoveInputLayer forLinkText"><%cwStr(xValue)%></span>
  <%End If
End Sub

'************************************************************************
'*  関数名      : asCreateHtmlOrderCount
'*  機能概要    : 発注数セルの中のHtmlを作成する
'*  引数        : vIdx_X：横(表示対象期間)のインデックス
'*              : vIdx_Y：縦(行)のインデックス
'*              : vAddDays：日付加算用インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asCreateHtmlOrderCount(ByVal vIdx_X,ByVal vIdx_Y,ByVal vAddDays)
    Const IDX_DELIVERYDATE_START          = 33  '納品日0
    Dim xValue
    xValue = apMeisaiDBResult.RecordTbl(vIdx_X, vIdx_Y)
    If apMeisaiDBResult.RecordTbl(IDX_DELIVERYDATE_START + vAddDays, vIdx_Y) > 0 Then
        '発注量0～発注量27に対応する納品日0～納品日27の値が0より大きかったらテキスト入力%>
        <input type="text" id="idOrderCount_X<%cwStr(cfZeroFmt(vAddDays,2))%>_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>" class="OrderCount_text txtNum7" value="<%cwStr(xValue)%>" maxlength="7"/>
        <input type="hidden" id="idOrderCountBeforeInput_X<%cwStr(cfZeroFmt(vAddDays,2))%>_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>" value="<%cwStr(xValue)%>"/>
  <%Else
        '発注量0～発注量27に対応する納品日0～納品日27の値が0以下はラベル表示
        cwStr(xValue)
    End If
End Sub

'************************************************************************
'*  関数名      : asCreateHtmlInformationForUpdateWork
'*  機能概要    : 更新に必要な情報をhiddenで作成
'*  引数        : vIdx_Y：縦(行)のインデックス
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asCreateHtmlInformationForUpdateWork(ByVal vIdx_Y)
    Const CON_IDX_ORDERRECOMMENDATIONCOUNT      = 4 '発注勧告数
    Const CON_IDX_STORECODE                     = 61 '店舗CD
    Const CON_IDX_DEPARTMENTCODE                = 62 '部門CD
    Const CON_IDX_INGREDIENTSCODE               = 63 '食材CD
    Const CON_IDX_UNITPRICE                     = 64 '単価
    Const CON_IDX_INGREDIENTSNAME               = 65 '食材名【規格】
    Const CON_IDX_UNITPRICEUNIT                 = 66 '単価単位
    Const CON_IDX_ORDERUNIT                     = 67 '発注単位
    Const CON_IDX_NUMBEROFORDERUNIT             = 68 '入数
    Const CON_IDX_LOGISTICSCENTERCODE           = 69 '物流ｾﾝﾀｰCD
    Const CON_IDX_SUPPLIERCODE                  = 70 '仕入先CD
    Const CON_IDX_LOGISTICSCENTERSUPPLIERCODE   = 71 '物流ｾﾝﾀｰ仕入先CD
%>
    <input type="hidden" id="idOrderRecommendationCount_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"    value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_ORDERRECOMMENDATIONCOUNT, vIdx_Y))%>"/>
    <input type="hidden" id="idStoreCode_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"                   value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_STORECODE, vIdx_Y))%>"/>
    <input type="hidden" id="idDepartmentCode_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"              value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_DEPARTMENTCODE, vIdx_Y))%>"/>
    <input type="hidden" id="idIngredientsCode_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"             value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_INGREDIENTSCODE, vIdx_Y))%>"/>
    <input type="hidden" id="idUnitPrice_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"                   value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_UNITPRICE, vIdx_Y))%>"/>
    <input type="hidden" id="idIngredientsName_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"             value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_INGREDIENTSNAME, vIdx_Y))%>"/>
    <input type="hidden" id="idUnitPriceUnit_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"               value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_UNITPRICEUNIT, vIdx_Y))%>"/>
    <input type="hidden" id="idOrderUnit_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"                   value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_ORDERUNIT, vIdx_Y))%>"/>
    <input type="hidden" id="idNumberOfOrderUnit_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"           value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_NUMBEROFORDERUNIT, vIdx_Y))%>"/>
    <input type="hidden" id="idLogisticsCenter_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"             value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_LOGISTICSCENTERCODE, vIdx_Y))%>"/>
    <input type="hidden" id="idSupplierCode_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>"                value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_SUPPLIERCODE, vIdx_Y))%>"/>
    <input type="hidden" id="idLogisticsCenterSupplierCode_Y<%cwStr(cfZeroFmt(vIdx_Y,2))%>" value="<%cwStr(apMeisaiDBResult.RecordTbl(CON_IDX_LOGISTICSCENTERSUPPLIERCODE, vIdx_Y))%>"/>
<%
End Sub

'************************************************************************
'*  関数名      : asSetColor_ShipmentCount
'*  機能概要    : 出荷数の背景色を設定する
'*  引数        : vIdx_Y：縦(行)のインデックス
'*              : vAddDays：日付加算用インデックス
'*              : rClassRowColor_AverageShipmentCount：背景色クラス
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asSetColor_ShipmentCount(ByVal vIdx_Y,ByVal vAddDays,ByRef rClassRowColor_AverageShipmentCount)
    Const IDX_AVERAGESHIPMENTCOUNT  = 3 '平均出荷数
    Dim xTempDate
    If rClassRowColor_AverageShipmentCount <> "" Then
        '既に背景色が設定されている場合は、以降もその背景色が使われる為、処理終了
        Exit Sub
    End If

    If apMeisaiDBResult.RecordTbl(IDX_AVERAGESHIPMENTCOUNT, vIdx_Y) = 0 Then
        '平均出荷数 = 0 の場合は平均出荷数用の背景色は設定しない為、クラスにdummyを設定
        rClassRowColor_AverageShipmentCount = " dummy"
        Exit Sub
    End If

    xTempDate = DateAdd("d",vAddDays,apdateDisplayPeriodCoveredFrom)    '表示対象期間From + インデックスの日付
    
    If cfFormatDateYMD(Date) <= cfFormatDateYMD(xTempDate) Then
        '日付がシステム日以降の場合、平均出荷数用の背景色を設定する
        rClassRowColor_AverageShipmentCount = " AverageShipmentCount_BackgroundColor"
    Else
        rClassRowColor_AverageShipmentCount = ""
    End If
End Sub
%>
