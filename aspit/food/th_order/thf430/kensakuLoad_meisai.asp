<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf430/include_ajax.asp"-->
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.7 【保守対応】発注数量が0.5以下の場合に空白で表示されてしまう不具合修正(help-1249) by 末永
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'*              : Rev 18.1.26【保守対応】表示順選択時内部エラー対応 by 末永
'*              : Rev 20.6.5   No.139 ホンダ開発様の発注入力における仕様改修の件（s-1063） by 田村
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrKensakuType            = apRequestDataMap.GetStr("strKensakuType")
    aplngTenpo                  = apRequestDataMap.GetLng("lngTenpo", 0)
    aplngDateType               = apRequestDataMap.GetLng("lngDateType", P_CON_DATE_TYPE_HACCHU_DATE)
    apstrReqHatchuSoteibi       = apRequestDataMap.GetStr("dateHacchuSouteibi")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngSortOrder              = apRequestDataMap.GetLng("lngSortOrder", 0)
    apstrHacchuBunrui           = apRequestDataMap.GetStr("strHacchuBunrui")
    apstrShiiresakiHaisou       = apRequestDataMap.GetStr("strShiiresakiHaisou")
    aplngShiiresaki             = apRequestDataMap.GetLng("lngShiiresaki", 0)
    aplngShokuzaiDaiBunrui      = apRequestDataMap.GetLng("lngShokuzaiDaiBunrui", 0)
    aplngShokuzaiChuBunrui      = apRequestDataMap.GetLng("lngShokuzaiChuBunrui", 0)
    apstrShokuzaiCdFrom         = apRequestDataMap.GetStr("strShokuzaiCdFrom")
    apstrShokuzaiCdTo           = apRequestDataMap.GetStr("strShokuzaiCdTo")
    apstrShokuzaiCd             = Replace(apRequestDataMap.GetStr("strShokuzaiCd"), vbLf, ",")
    aplngShokuzaiCdShiteiMethod = apRequestDataMap.GetLng("lngShokuzaiCdShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngPageHoukou             = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber              = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Select Case apstrKensakuType
        Case "imgCmdSearch"
            Call csCollectOperationLog("検索実行")
        Case "imgCmdOrderEnteredSearch"
            Call csCollectOperationLog("発注入力済検索")
        End Select
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngDateType＝【" & aplngDateType & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrReqHatchuSoteibi＝【" & apstrReqHatchuSoteibi & "】")
        Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngShiiresaki＝【" & aplngShiiresaki & "】")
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
        
        If apstrSourceId = "" Then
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    
    If apstrSourceId = "" Then '検索実行 or 発注入力済検索
        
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
        
    ElseIf apstrSourceId = "asDetailLayer_Insert" Then
        '明細内容は既に反映済、さらにレイヤ内容で上書きかかっているのでここでは何もしない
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
    
End Sub

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注入力更新ソフメリ対応] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'************************************************************************
    Dim xarrShokuzaiList()                  '食材データリスト
    Dim xHaisouPatternDBResult              '仕入先配送パターンリストのDBResult
    Dim xarrHaisouPossibleHaisouPatternList '配送可能な配送パターンリスト
    Dim xObjVbsOrder
    Dim xstrCurrentHatchuSoteibi
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    '○発注想定日の検証
    Set xObjVbsOrder = New vbs_order_cpt
    Call xObjVbsOrder.SetRequiredItem(agstrLogName, agblnDebugMode)
    If apstrKensakuType = "imgCmdOrderEnteredSearch" Then
        If aplngDateType = P_CON_DATE_TYPE_HACCHU_DATE Then
            '発注入力済み検索かつ、発注想定日指定だけ、共通部品の[発注入力済み検索ﾌﾗｸﾞ]をTrueにする（※納品日指定だと共通処理のこのフラグは使えない）
            xObjVbsOrder.IsEnteredSearch = True
        End If
    End If
    xstrCurrentHatchuSoteibi = xObjVbsOrder.cfGetHatchuSoteibi()
    If apstrReqHatchuSoteibi < xstrCurrentHatchuSoteibi Then
        '"入力した発注日を過ぎました。<br>検索実行からやり直してください。"
        aplngResultCode = P_CON_RESULT_CODE_HACCHU_DATE_PAST
        Set xObjVbsOrder = Nothing
        Exit Function
    End If
    Select Case aplngDateType
    Case P_CON_DATE_TYPE_HACCHU_DATE
        '発注想定日指定の場合、apstrReqHatchuSoteibi = apstrReqHatchuSoteibi（つまり指定そのまま）
        apstrNouhinDate = ""
    Case P_CON_DATE_TYPE_NOUHIN_DATE
        '納品日指定の場合、発注想定日はvbs_order_cpt共通部品で取得した日付を使用する。
        apstrNouhinDate = apstrReqHatchuSoteibi
        apstrReqHatchuSoteibi = xstrCurrentHatchuSoteibi
    End Select
    
    '○抽出最大件数の取得
    If Not afGetMaxHacchuCount(aplngMaxHacchuCount) Then
        Set xObjVbsOrder = Nothing
        Exit Function
    End If
    
    '○店舗CDの取得
    If apblnIsTenpo Then
        aplngTenpoCd = aplngLogonTenpoCd
    Else
        aplngTenpoCd = cfGetTenpoCd_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrReqHatchuSoteibi, aplngLogonKigyoCd, aplngTenpo, agblnDebugMode)
    End If
    
    '○食材データリストの取得
    If Not afGetShokuzaiData(xObjVbsOrder, xarrShokuzaiList) Then
        Set xObjVbsOrder = Nothing
        Exit Function
    End If
    
    '○仕入先配送パターンリストの取得
    If Not afGetHaisouPatternList(xHaisouPatternDBResult) Then
        Set xObjVbsOrder = Nothing
        Exit Function
    End If
    
    '○配送可能な配送パターンリストの取得
    If Not afGetListOfHaisouPossibleHaisouPattern(xObjVbsOrder, xHaisouPatternDBResult, xarrHaisouPossibleHaisouPatternList) Then
        Set xObjVbsOrder = Nothing
        Exit Function
    End If
    Set xObjVbsOrder = Nothing
    
    '○ワークテーブル[WH_発注入力更新2014]登録
    If Not afInsertTemporaryWork_INSERT(xarrHaisouPossibleHaisouPatternList, xarrShokuzaiList) Then
        Exit Function
    End If
    
    If apstrKensakuType = "imgCmdOrderEnteredSearch" Then
        '○発注済み検索対象外レコードの削除
        If Not afDeleteTemporaryWork_NoData() Then
            Exit Function
        End If
    End If
    
    '○ワークテーブル[WH_発注入力更新ソフメリ対応]登録
    If Not afInsertWork_INSERT() Then
        Exit Function
    End If
    
    '○ワークテーブル[WH_発注入力更新ソフメリ対応]の更新
    If Not afInsertWork_UPDATE() Then
        Exit Function
    End If
    
    If apstrKensakuType = "imgCmdOrderEnteredSearch" Then
        '○発注済み検索対象外レコードの削除
        If Not afDeleteWork_NoData() Then
            Exit Function
        End If
    End If
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afGetMaxHacchuCount(ByRef rlngMaxHacchuCount)
'************************************************************************
'*  関数名      : Function afGetMaxHacchuCount
'*  機能概要    : 抽出最大件数の取得
'*  引数        : ByRef rlngMaxHacchuCount : 抽出最大件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetMaxHacchuCount = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " [発注入力表示件数]"
    xSql = xSql & " FROM [M_発注表示件数]"
    xSql = xSql & " WHERE [企業CD] IN (0, ?)"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD] DESC"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetMaxHacchuCount(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngMaxHacchuCount = cfTryCLng(xDBResult.FirstData, 10000)
        afGetMaxHacchuCount = True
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


Function afGetShokuzaiData(ByVal vObjVbsOrder, ByRef rarrShokuzaiList)
'************************************************************************
'*  関数名      : Function afGetShokuzaiData
'*  機能概要    : 食材データリストの取得
'*  引数        : ByVal vObjVbsOrder       : vbs_orderオブジェクト(IN)
'*              : ByRef rarrShokuzaiList   : 食材データリスト(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xarrDummy()
    Dim xTemp
    
    afGetShokuzaiData = False
    
    ReDim xarrDummy(0,0)
    xarrDummy(0,0) = 12 '発注単位名称を明細に表示
    xTemp = vObjVbsOrder.cfGetShokuzaiData(aplngTenpoCd _
                                          ,0 _
                                          ,0 _
                                          ,apstrReqHatchuSoteibi _
                                          ,"" _
                                          ,xarrDummy _
                                          ,Left(apstrHacchuBunrui, 1) _
                                          ,cfIIf(apstrHacchuBunrui = "0", "0", Mid(apstrHacchuBunrui, 3)) _
                                          ,aplngShokuzaiDaiBunrui _
                                          ,aplngShokuzaiChuBunrui _
                                          ,aplngShiiresaki _
                                          ,0 _
                                          ,"" _
                                          ,apstrShokuzaiCdFrom _
                                          ,apstrShokuzaiCdTo _
                                          ,apstrShokuzaiCd _
                                          ,(aplngShokuzaiCdShiteiMethod - 1) _
                                          ,apstrShokuzaiName _
                                          ,aplngMaxHacchuCount _
                                          ,rarrShokuzaiList)
    If xTemp > 0 Then
        If xTemp <= aplngMaxHacchuCount Then
            'OK
            afGetShokuzaiData = True
        Else
            '抽出最大件数超過
            aplngResultCode = P_CON_RESULT_CODE_LIMIT_EXCEEDED
        End If
    ElseIf xTemp = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Else
        Call csWriteErrorLog("afGetShokuzaiData(kensaku_vbs.asp)", "Failed : " & err.Description)
        If vObjVbsOrder.IsSystemRetryPossible Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End If
    
End Function


Function afGetHaisouPatternList(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afGetHaisouPatternList
'*  機能概要    : 仕入先配送パターンリストの取得
'*  引数        : ByRef rDBResult : 仕入先配送パターンリストのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : vbs_order_cpt.aspのcfGetShiiresakiHaisoPatternとおおよそ同等
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetHaisouPatternList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 配送基本.[仕入先CD]"
    xSql = xSql & ",配送基本.[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",0 AS 配送ﾊﾟﾀｰﾝ営業所CD"
    xSql = xSql & ",0 AS 配送ﾊﾟﾀｰﾝ店舗CD"
    xSql = xSql & ",0 AS 祝祭日休業設定"
    xSql = xSql & ",[M_企業仕入先].[仕入先略称] AS 仕入先名"
    xSql = xSql & ",配送基本.店舗営業所CD"
    xSql = xSql & ",[M_店舗仕入先選択].[優先順位]"
    xSql = xSql & " FROM [M_店舗仕入先選択] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
    xSql = xSql & " AND [M_企業仕入先].[発注未使用区分] <> 1"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " [M_配送基本2014].[企業CD]"
    xSql = xSql & ",[M_配送基本2014].[仕入先CD]"
    xSql = xSql & ",[M_配送基本2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",ISNULL([M_仕入先営業所設定].[営業所CD], 0) AS 店舗営業所CD"
    xSql = xSql & " FROM [M_配送基本2014] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = [M_配送基本2014].[企業CD]"
    xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
    xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = ?"
    xSql = xSql & " WHERE [M_配送基本2014].[企業CD] = ?"
    xSql = xSql & " AND [M_配送基本2014].[店舗CD] IN (0, ISNULL([M_仕入先営業所設定].[店舗CD], 0))"
    xSql = xSql & " AND [M_配送基本2014].[営業所CD] IN (0, ISNULL([M_仕入先営業所設定].[営業所CD], 0))"
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD:Numeric(8, 0)
    xSql = xSql & ") AS 配送基本"
    xSql = xSql & " ON 配送基本.[企業CD] = [M_店舗仕入先選択].[企業CD]"
    xSql = xSql & " AND 配送基本.[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
    xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = ?"
    xSql = xSql & " AND [M_店舗仕入先選択].[取引終了日] > ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)   '取引終了日:Varchar(10)
    If aplngShiiresaki > 0 Then
        xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)   '仕入先CD:Numeric(8, 0)
    End If
    If apstrKensakuType = "imgCmdOrderEnteredSearch" And aplngDateType = P_CON_DATE_TYPE_HACCHU_DATE Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [H_発注F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [H_発注F].[企業CD] = ?"
        xSql = xSql & " AND [H_発注F].[店舗CD] = ?"
        xSql = xSql & " AND [H_発注F].[部門CD] = 0"
        xSql = xSql & " AND [H_発注F].[納品日] BETWEEN ? AND ?"
        xSql = xSql & " AND [H_発注F].[配送ﾊﾟﾀｰﾝCD] = 配送基本.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " AND [H_発注F].[発注数量] > 0"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)                                   '納品日:Varchar(10)
        Call xParameterList.AddVarchar(cfFormatDateYMD(Dateadd("d",6,apstrReqHatchuSoteibi)), 10)   '納品日:Varchar(10)
    End If
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHaisouPatternList(kensakuLoad_meisai.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '配送パターン無し
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    'SQL文(営業所CD・店舗CD・祝祭日休業設定の取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " [営業所CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[祝祭日休業設定]"
    xSql = xSql & " FROM [M_配送基本2014] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] IN (0, ?)"
    xSql = xSql & " AND [仕入先CD] = ?"
    xSql = xSql & " AND [営業所CD] IN (0, ?)"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [店舗CD] DESC"
    xSql = xSql & ",[営業所CD] DESC"
    xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
    For xIdx = 0 To rDBResult.RecordCnt - 1
        xParameterList.Clear()
        
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)                  '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(rDBResult.RecordTbl(0, xIdx), 8, 0)  '仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(rDBResult.RecordTbl(6, xIdx), 4, 0)  '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(rDBResult.RecordTbl(1, xIdx), 4, 0)  '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHaisouPatternList(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            rDBResult.RecordTbl(2, xIdx) = xDBResult.RecordTbl(0, 0)    '営業所CD
            rDBResult.RecordTbl(3, xIdx) = xDBResult.RecordTbl(1, 0)    '店舗CD
            rDBResult.RecordTbl(4, xIdx) = xDBResult.RecordTbl(2, 0)    '祝祭日休業設定
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Set rDBResult = xDBResult
            Exit Function
        End Select
    Next
    Set xParameterList = Nothing
    
    afGetHaisouPatternList = True
    
End Function


Function afGetListOfHaisouPossibleHaisouPattern(ByVal vObjVbsOrder, ByVal vHaisouPatternDBResult, ByRef rReturnList)
'************************************************************************
'*  関数名      : Function afGetListOfHaisouPossibleHaisouPattern
'*  機能概要    : 配送可能な配送パターンリストの取得
'*  引数        : ByVal vObjVbsOrder            : vbs_orderオブジェクト(IN)
'*              : ByVal vHaisouPatternDBResult  : 仕入先配送パターンリストのDBResult(IN)
'*              : ByRef rReturnList             : 配送可能な配送パターンリスト(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : rReturnListについて
'*              : rReturnList( 0, xIdx) :仕入先CD
'*              : rReturnList( 1, xIdx) :仕入先名称
'*              : rReturnList( 2, xIdx) :営業所CD
'*              : rReturnList( 3, xIdx) :配送ﾊﾟﾀｰﾝCD
'*              : rReturnList( 4, xIdx) :配送ﾊﾟﾀｰﾝ営業所CD
'*              : rReturnList( 5, xIdx) :配送ﾊﾟﾀｰﾝ店舗CD
'*              : rReturnList( 6, xIdx) :納品日
'*              : rReturnList( 7, xIdx) :発注日（※発注想定日）
'*              : rReturnList( 8, xIdx) :配送部門CD（※固定０）
'*              : rReturnList( 9, xIdx) :配送区分(0:仕入先、1:配送部門)（※固定０）
'*              : rReturnList(10, xIdx) :発注曜日
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'************************************************************************
    Dim xlngShiiresakiCd            '仕入先CD
    Dim xlngHaisouPatternCd         '配送ﾊﾟﾀｰﾝCD
    Dim xlngHaisouPatternEigyoshoCd '配送ﾊﾟﾀｰﾝ営業所CD
    Dim xlngHaisouPatternTenpoCd    '配送ﾊﾟﾀｰﾝ店舗CD
    Dim vlngSpecialHoliDay          '祝祭日休業設定
    Dim xstrShiiresakiName          '仕入先名
    Dim xlngTenpoEigyoshoCd         '店舗営業所CD
    Dim xTempNouhinDate             '配送可否判定用の納品日
    Dim xMaxNouhinDate              '配送可否判定用の納品日の上限
    Dim xIdx
    
    afGetListOfHaisouPossibleHaisouPattern = False
    
    For xIdx = 0 To vHaisouPatternDBResult.RecordCnt - 1
        xlngShiiresakiCd            = CLng(vHaisouPatternDBResult.RecordTbl(0, xIdx))
        xlngHaisouPatternCd         = CLng(vHaisouPatternDBResult.RecordTbl(1, xIdx))
        xlngHaisouPatternEigyoshoCd = CLng(vHaisouPatternDBResult.RecordTbl(2, xIdx))
        xlngHaisouPatternTenpoCd    = CLng(vHaisouPatternDBResult.RecordTbl(3, xIdx))
        vlngSpecialHoliDay          = CLng(vHaisouPatternDBResult.RecordTbl(4, xIdx))
        xstrShiiresakiName          = CStr(vHaisouPatternDBResult.RecordTbl(5, xIdx))
        xlngTenpoEigyoshoCd         = CLng(vHaisouPatternDBResult.RecordTbl(6, xIdx))
        
        Select Case aplngDateType
        Case P_CON_DATE_TYPE_HACCHU_DATE
            '発注想定日指定の場合…
            '配送可否判定用の納品日は発注想定日～発注想定日+28日
            xTempNouhinDate = CDate(apstrReqHatchuSoteibi)
            xMaxNouhinDate = DateAdd("d", 28, apstrReqHatchuSoteibi)
        Case P_CON_DATE_TYPE_NOUHIN_DATE
            '納品日指定の場合は指定日1日
            xTempNouhinDate = CDate(apstrNouhinDate)
            xMaxNouhinDate = xTempNouhinDate
        End Select
        
        Do While xTempNouhinDate <= xMaxNouhinDate
            '指定の仕入先配送パターンが配送可否判定用の納品日で配送可能かチェックする
            Select Case vObjVbsOrder.cfCheckShiiresakiHaisoPossible("" _
                                                                   ,"" _
                                                                   ,aplngLogonKigyoCd _
                                                                   ,aplngTenpoCd _
                                                                   ,0 _
                                                                   ,xlngShiiresakiCd _
                                                                   ,xstrShiiresakiName _
                                                                   ,xlngTenpoEigyoshoCd _
                                                                   ,xlngHaisouPatternCd _
                                                                   ,xlngHaisouPatternEigyoshoCd _
                                                                   ,xlngHaisouPatternTenpoCd _
                                                                   ,vlngSpecialHoliDay _
                                                                   ,cfFormatDateYMD(xTempNouhinDate) _
                                                                   ,apstrReqHatchuSoteibi _
                                                                   ,"" _
                                                                   ,rReturnList)
            Case -99
                '処理エラー
                If vObjVbsOrder.IsSystemRetryPossible Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
                Exit Function
            Case 0
                '配送不可…ループ続行
            Case 1
                '配送可能…ループ離脱
                Exit Do
            End Select
            If aplngDateType = P_CON_DATE_TYPE_NOUHIN_DATE Then
                Exit Do
            End If
            
            '日付を一日進めて次の判定
            xTempNouhinDate = DateAdd("d", 1, xTempNouhinDate)
        Loop
    Next
    If Not IsArray(rReturnList) Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    End If
    
    afGetListOfHaisouPossibleHaisouPattern = True
    
End Function


Function afInsertTemporaryWork_INSERT(ByVal vHaisouPatternList, ByVal vShokuzaiList)
'************************************************************************
'*  関数名      : Function afInsertTemporaryWork_INSERT
'*  機能概要    : ワークテーブル[WH_発注入力更新2014]登録
'*  引数        : ByVal vHaisouPatternList : 配送可能な配送パターンリスト
'*              : ByVal vShokuzaiList      : 食材データリスト
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    '配送可能な配送パターンリスト
    Const X_COL_H_SHIIRESAKI_CD     = 0  '仕入先CD
    Const X_COL_H_HAISOU_PATTERN_CD = 3  '配送ﾊﾟﾀｰﾝCD
    Const X_COL_H_NOUHIN_DATE       = 6  '納品日
    Const X_COL_H_HAISOU_KUBUN      = 9  '配送区分
    '食材データリスト
    Const X_COL_S_SHIIRESAKI_CD     = 11 '仕入先CD
    Const X_COL_S_HAISOU_BUMON_CD   = 12 '配送部門CD
    Const X_COL_S_HAISOU_PATTERN_CD = 22 '配送ﾊﾟﾀｰﾝCD
    Const X_COL_S_SHOKUZAI_DATE_F   = 24 '開始日
    Const X_COL_S_SHOKUZAI_DATE_T   = 25 '終了日
    Dim xIdxH
    Dim xIdxS
    
    afInsertTemporaryWork_INSERT = False
    
    For xIdxH = 0 To Ubound(vHaisouPatternList,2)
        For xIdxS = 0 To Ubound(vShokuzaiList,2)
            If CLng(vHaisouPatternList(X_COL_H_HAISOU_KUBUN, xIdxH)) = 0 And _
               CLng(vHaisouPatternList(X_COL_H_SHIIRESAKI_CD, xIdxH)) = CLng(vShokuzaiList(X_COL_S_SHIIRESAKI_CD, xIdxS)) And _
               CLng(vHaisouPatternList(X_COL_H_HAISOU_PATTERN_CD, xIdxH)) = CLng(vShokuzaiList(X_COL_S_HAISOU_PATTERN_CD, xIdxS)) And _
               CLng(vShokuzaiList(X_COL_S_HAISOU_BUMON_CD, xIdxS)) = 0 And _
               CStr(vShokuzaiList(X_COL_S_SHOKUZAI_DATE_F, xIdxS)) <= CStr(vHaisouPatternList(X_COL_H_NOUHIN_DATE, xIdxH)) And _
               CStr(vShokuzaiList(X_COL_S_SHOKUZAI_DATE_T, xIdxS)) > CStr(vHaisouPatternList(X_COL_H_NOUHIN_DATE, xIdxH)) Then
                '仕入先配送で、仕入先CDと配送パターンCDが一致、かつ 食材の配送部門CD＝０ かつ 開始日≦納品日＜終了日
                '…を満たした場合に[WH_発注入力更新2014]に登録
                If Not afInsertTemporaryWork_INSERT_Sub(vHaisouPatternList, xIdxH, vShokuzaiList, xIdxS) Then
                    Exit Function
                End If
            End If
        Next
    Next
    
    afInsertTemporaryWork_INSERT = True
    
End Function


Function afInsertTemporaryWork_INSERT_Sub(vHaisouPatternList, vIdxH, vShokuzaiList, vIdxS)
'************************************************************************
'*  関数名      : Function afInsertTemporaryWork_INSERT_Sub
'*  機能概要    : ワークテーブル[WH_発注入力更新2014]登録（レコード単位処理）
'*  引数        : ByVal vHaisouPatternList : 配送可能な配送パターンリスト
'*              : ByVal vIdxH              : 配送可能な配送パターンリストのINDEX
'*              : ByVal vShokuzaiList      : 食材データリスト
'*              : ByVal vIdxS              : 食材データリストのINDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 18.1.26【保守対応】表示順選択時内部エラー対応 by 末永
'************************************************************************
    '配送可能な配送パターンリスト
    Const X_COL_H_EIGYOSHO_CD       = 2  '営業所CD
    Const X_COL_H_NOUHIN_DATE       = 6  '納品日
    Const X_COL_H_HACCHU_DATE       = 7  '発注日
    '食材データリスト
    Const X_COL_S_SHOKUZAI_CD       = 0  '企業食材CD
    Const X_COL_S_SHOKUZAI_NAME     = 2  '企業食材名称
    Const X_COL_S_SHOKUZAI_KANA_NAME= 3  '企業ｶﾅ名称
    Const X_COL_S_KIKAKU            = 4  '規格
    Const X_COL_S_IRISU             = 5  '入数
    Const X_COL_S_DECIMAL_HACCHU    = 6  '小数発注
    Const X_COL_S_HACCHU_TANI       = 7  '発注単位
    Const X_COL_S_TANKA_TANI        = 8  '単価単位
    Const X_COL_S_SHIIRESAKI_CD     = 11 '仕入先CD
    Const X_COL_S_HAISOUBUMON_CD    = 11 '配送部門CD
    Const X_COL_S_SHIIRESAKI_NAME   = 13 '仕入先名
    Const X_COL_S_DAIBUNRUI_CD      = 14 '大分類CD
    Const X_COL_S_DAIBUNRUI_NAME    = 15 '大分類名
    Const X_COL_S_CHUBUNRUI_CD      = 17 '中分類CD
    Const X_COL_S_CHUBUNRUI_NAME    = 18 '中分類名
    Const X_COL_S_HACCHU_BUNRUI_CD  = 19 '発注分類CD
    Const X_COL_S_PRIORITY          = 20 '優先順位
    Const X_COL_S_HAISOU_PATTERN_CD = 22 '配送ﾊﾟﾀｰﾝCD
    Const X_COL_S_LIMIT_AMOUNT      = 38 '発注量制限数
    Const X_COL_S_HANSEIHIN_KUBUN                = 26 '半製品区分
    Const X_COL_S_TENPO_TANKA_TEKIYO_FLAG        = 27 '店舗単価適用ﾌﾗｸﾞ
    Const X_COL_S_TENPO_BAIKA                    = 28 '店舗売価
    Const X_COL_S_HONBU_BAIKA                    = 29 '本部売価
    Const X_COL_S_NEW_FURIKAKAE_TANKA_DATE       = 30 '新振替単価開始日
    Const X_COL_S_FURIKAE_TANKA_TEKIYO_KUBUN     = 31 '振替単価適用区分
    Const X_COL_S_FURIKAE_TANKA                  = 32 '振替単価
    Const X_COL_S_NEW_FURIKAE_TANKA_TEKIYO_KUBUN = 33 '新振替単価適用区分
    Const X_COL_S_NEW_FURIKAE_TANKA              = 34 '新振替単価
    Const X_COL_S_NEW_HANSEIHIN_DATE             = 35 '新半製品開始日
    Const X_COL_S_HANSEIHIN_GENKA                = 36 '半製品原価
    Const X_COL_S_NEW_HANSEIHIN_GENKA            = 37 '新半製品原価
    
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTanka
    Dim xHacchuTanka
    
    afInsertTemporaryWork_INSERT_Sub = False
    
    '単価の算出
    xTanka = 0
    Select Case CLng(vShokuzaiList(X_COL_S_HANSEIHIN_KUBUN, vIdxS))
    Case 0  '食材の場合
        'If CLng(vShokuzaiList(X_COL_S_HAISOUBUMON_CD, vIdxS)) = 0 Then
            '仕入先前提
            If CLng(vShokuzaiList(X_COL_S_TENPO_TANKA_TEKIYO_FLAG, vIdxS)) = 1 Then
                xTanka = CCur(vShokuzaiList(X_COL_S_TENPO_BAIKA, vIdxS)) '店舗売価
            Else
                xTanka = CCur(vShokuzaiList(X_COL_S_HONBU_BAIKA, vIdxS)) '本部売価
            End If
        'Else
            '配送部門はなし
        'End If
    Case 1  '半製品の場合…ベース単価 * (UP割合) + (UP金額)
        If CStr(vHaisouPatternList(X_COL_H_NOUHIN_DATE, vIdxH)) < CStr(vShokuzaiList(X_COL_S_NEW_HANSEIHIN_DATE, vIdxS)) Then
            xTanka = CCur(vShokuzaiList(X_COL_S_NEW_HANSEIHIN_GENKA, vIdxS)) '新半製品原価
        Else
            xTanka = CCur(vShokuzaiList(X_COL_S_HANSEIHIN_GENKA, vIdxS)) '半製品原価
        End If
        If CStr(vHaisouPatternList(X_COL_H_NOUHIN_DATE, vIdxH)) < CStr(vShokuzaiList(X_COL_S_NEW_FURIKAKAE_TANKA_DATE, vIdxS)) Then
            '新振替単価適用
            Select Case CLng(vShokuzaiList(X_COL_S_NEW_FURIKAE_TANKA_TEKIYO_KUBUN, vIdxS))
            Case 0  'UP率
                xTanka = xTanka * (1 + CCur(vShokuzaiList(X_COL_S_NEW_FURIKAE_TANKA, vIdxS)) * 0.01)
            Case 1  'UP金額
                xTanka = xTanka + CCur(vShokuzaiList(X_COL_S_NEW_FURIKAE_TANKA, vIdxS))
            Case 2  '金額
                xTanka = CCur(vShokuzaiList(X_COL_S_NEW_FURIKAE_TANKA, vIdxS))
            End Select
        Else
            '旧振替単価適用
            Select Case CLng(vShokuzaiList(X_COL_S_FURIKAE_TANKA_TEKIYO_KUBUN, vIdxS))
            Case 0  'UP率
                xTanka = xTanka * (1 + CCur(vShokuzaiList(X_COL_S_FURIKAE_TANKA, vIdxS)) * 0.01)
            Case 1  'UP金額
                xTanka = xTanka + CCur(vShokuzaiList(X_COL_S_FURIKAE_TANKA, vIdxS))
            Case 2  '金額
                xTanka = CCur(vShokuzaiList(X_COL_S_FURIKAE_TANKA, vIdxS))
            End Select
        End If
    End Select
    
    '単価：小数２桁まで有効
    xTanka = Fix((xTanka+0.005)*100)/100
    '発注単価 ＝ 単価 * 入数
    xHacchuTanka = xTanka * vShokuzaiList(X_COL_S_IRISU, vIdxS)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_発注入力更新2014] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[食材CD]"
    xSql = xSql & ",[食材名]"
    xSql = xSql & ",[食材ｶﾅ名]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[発注締済量]"
    xSql = xSql & ",[発注量制限数]"
    xSql = xSql & ",[小数発注]"
    xSql = xSql & ",[発注単位]"
    xSql = xSql & ",[単価単位]"
    xSql = xSql & ",[発注単価]"
    xSql = xSql & ",[単価]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[大分類名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[中分類CD]"
    xSql = xSql & ",[中分類名]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[摘要更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                                   '<SESSIONID, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                                 '<作成日時, varchar(19),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                 '<企業CD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)                                      '<店舗CD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 4, 0)                                                 '<部門CD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vHaisouPatternList(X_COL_H_NOUHIN_DATE, vIdxH), 10)      '<納品日, varchar(10),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_SHOKUZAI_CD, vIdxS), 13)           '<食材CD, varchar(13),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_SHOKUZAI_NAME, vIdxS), 50)         '<食材名, varchar(50),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_SHOKUZAI_KANA_NAME, vIdxS), 50)    '<食材ｶﾅ名, varchar(50),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_KIKAKU, vIdxS), 20)                '<規格, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddMoney(vShokuzaiList(X_COL_S_IRISU, vIdxS))                       '<入数, money,>
    xSql = xSql & ",?"
    Call xParameterList.AddMoney(0)                                                         '<発注締済量, money,>
    xSql = xSql & ",?"
    Call xParameterList.AddMoney(vShokuzaiList(X_COL_S_LIMIT_AMOUNT, vIdxS))                '<発注量制限数, money,>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vShokuzaiList(X_COL_S_DECIMAL_HACCHU, vIdxS), 1, 0)      '<小数発注, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_HACCHU_TANI, vIdxS), 8)            '<発注単位, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_TANKA_TANI, vIdxS), 8)             '<単価単位, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddMoney(xHacchuTanka)                                              '<発注単価, money,>
    xSql = xSql & ",?"
    Call xParameterList.AddMoney(xTanka)                                                    '<単価, money,>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vShokuzaiList(X_COL_S_SHIIRESAKI_CD, vIdxS), 8, 0)       '<仕入先CD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 8, 0)                                                 '<配送部門CD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_SHIIRESAKI_NAME, vIdxS), 50)       '<仕入先名, varchar(50),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vHaisouPatternList(X_COL_H_EIGYOSHO_CD, vIdxH), 3, 0)    '<営業所CD, numeric(3,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vShokuzaiList(X_COL_S_DAIBUNRUI_CD, vIdxS), 4, 0)        '<大分類CD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_DAIBUNRUI_NAME, vIdxS), 50)        '<大分類名, varchar(50),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 4, 0)                                                 '<科目CD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vShokuzaiList(X_COL_S_CHUBUNRUI_CD, vIdxS), 4, 0)        '<中分類CD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vShokuzaiList(X_COL_S_CHUBUNRUI_NAME, vIdxS), 50)        '<中分類名, varchar(50),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vShokuzaiList(X_COL_S_HACCHU_BUNRUI_CD, vIdxS), 4, 0)    '<発注分類CD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vShokuzaiList(X_COL_S_PRIORITY, vIdxS), 4, 0)            '<優先順位, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vShokuzaiList(X_COL_S_HAISOU_PATTERN_CD, vIdxS), 4, 0)   '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vHaisouPatternList(X_COL_H_HACCHU_DATE, vIdxH), 20)      '<発注日, varchar(10),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 1, 0)                                                 '<更新ﾌﾗｸﾞ, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 1, 0)                                                 '<摘要更新ﾌﾗｸﾞ, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                                     '<ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ")"
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTemporaryWork_INSERT_Sub(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertTemporaryWork_INSERT_Sub = True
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


Function afDeleteTemporaryWork_NoData()
'************************************************************************
'*  関数名      : Function afDeleteTemporaryWork_NoData
'*  機能概要    : 発注済み検索対象外レコードの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    If apstrKensakuType <> "imgCmdOrderEnteredSearch" Then
        afDeleteTemporaryWork_NoData = True
        Exit Function
    End If
    
    afDeleteTemporaryWork_NoData = False
    
    Set xParameterList = New ParameterList
    'SQL文([H_発注F]無しを消す)
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注入力更新2014] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [H_発注F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [H_発注F].[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND [H_発注F].[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND [H_発注F].[部門CD] = 0"
    xSql = xSql & " AND [H_発注F].[仕入先CD] = [WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & " AND [H_発注F].[納品日] = [WH_発注入力更新2014].[納品日]"
    xSql = xSql & " AND [H_発注F].[科目CD] = 0"
    xSql = xSql & " AND [H_発注F].[企業食材CD] = [WH_発注入力更新2014].[食材CD]"
    xSql = xSql & " AND [H_発注F].[配送ﾊﾟﾀｰﾝCD] = [WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ")"
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTemporaryWork_NoData(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTemporaryWork_NoData = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    xParameterList.Clear
    
    
    'SQL文(発注数量=0 AND 発注締済量=0を消す)
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注入力更新2014] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",SUM(ISNULL(CASE WHEN [発注締ﾌﾗｸﾞ] = 0 THEN [発注数量] ELSE 0 END, 0)) AS 発注数量"
    xSql = xSql & ",SUM(ISNULL(CASE WHEN [発注締ﾌﾗｸﾞ] = 1 THEN [発注数量] ELSE 0 END, 0)) AS 発注締済量"
    xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ") AS 発注集計"
    xSql = xSql & " WHERE 発注集計.[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND 発注集計.[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND 発注集計.[部門CD] = 0"
    xSql = xSql & " AND 発注集計.[仕入先CD] = [WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & " AND 発注集計.[納品日] = [WH_発注入力更新2014].[納品日]"
    xSql = xSql & " AND 発注集計.[科目CD] = 0"
    xSql = xSql & " AND 発注集計.[企業食材CD] = [WH_発注入力更新2014].[食材CD]"
    xSql = xSql & " AND 発注集計.[配送ﾊﾟﾀｰﾝCD] = [WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & " AND 発注集計.発注数量 = 0"
    xSql = xSql & " AND 発注集計.発注締済量 = 0"
    xSql = xSql & ")"
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTemporaryWork_NoData(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTemporaryWork_NoData = True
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


Function afInsertWork_INSERT()
'************************************************************************
'*  関数名      : Function afInsertWork_INSERT
'*  機能概要    : ワークテーブル[WH_発注入力更新ソフメリ対応]登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 18.1.26【保守対応】表示順選択時内部エラー対応 by 末永
'*              : Rev 20.6.5   No.139 ホンダ開発様の発注入力における仕様改修の件（s-1063） by 田村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_INSERT = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_発注入力更新ソフメリ対応]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[食材CD]"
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
    xSql = xSql & ",[単価単位]"
    xSql = xSql & ",[発注単価]"
    xSql = xSql & ",[単価]"
    xSql = xSql & ",[金額]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[大分類名]"
    xSql = xSql & ",[中分類CD]"
    xSql = xSql & ",[中分類名]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[摘要文言]"
    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[摘要更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[提供時間名称]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[自社管理項目]"
    xSql = xSql & ",[検索時実施日]"
    xSql = xSql & ",[検索時食種名]"
    xSql = xSql & ",[検索時提供時間CD]"
    xSql = xSql & ",[検索時料理名]"
    xSql = xSql & ",[検索時摘要文言]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [WH_発注入力更新2014].[SESSIONID]"
    xSql = xSql & ",[WH_発注入力更新2014].[作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ",[WH_発注入力更新2014].[企業CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[納品日]"
    xSql = xSql & ",[WH_発注入力更新2014].[食材CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[食材名]"
    xSql = xSql & ",[WH_発注入力更新2014].[食材ｶﾅ名]"
    xSql = xSql & ",[WH_発注入力更新2014].[規格]"
    xSql = xSql & ",[WH_発注入力更新2014].[入数]"
    xSql = xSql & ",[WH_発注入力更新2014].[発注締済量]"
    xSql = xSql & ",ISNULL(CONVERT(varchar, [H_発注F].[ID]), 'NEW') AS [ID]"
    xSql = xSql & ",ISNULL([H_発注F].[発注数量], 0) AS [検索時発注量]"
    xSql = xSql & ",ISNULL([H_発注F].[発注数量], 0) AS [発注量]"
    xSql = xSql & ",[WH_発注入力更新2014].[発注量制限数]"
    xSql = xSql & ",[WH_発注入力更新2014].[小数発注]"
    xSql = xSql & ",[WH_発注入力更新2014].[発注単位]"
    xSql = xSql & ",[WH_発注入力更新2014].[単価単位]"
    xSql = xSql & ",[WH_発注入力更新2014].[発注単価]"
    xSql = xSql & ",[WH_発注入力更新2014].[単価]"
    xSql = xSql & ",ROUND(ISNULL([H_発注F].[発注数量], 0) * [WH_発注入力更新2014].[発注単価] + 0.49, 0) AS [金額]"
    xSql = xSql & ",[WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[仕入先名]"
    xSql = xSql & ",[WH_発注入力更新2014].[営業所CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[大分類CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[大分類名]"
    xSql = xSql & ",[WH_発注入力更新2014].[中分類CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[中分類名]"
    xSql = xSql & ",[WH_発注入力更新2014].[発注分類CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[優先順位]"
    xSql = xSql & ",[WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[WH_発注入力更新2014].[発注日]"
    xSql = xSql & ",ISNULL([H_発注F].[摘要文言], '') AS [摘要文言]"
    xSql = xSql & ",0 AS [更新ﾌﾗｸﾞ]"
    xSql = xSql & ",0 AS [摘要更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[WH_発注入力更新2014].[ﾕｰｻﾞID]"
    xSql = xSql & ",ISNULL([H_発注F].[実施日], '') AS [実施日]"
    xSql = xSql & ",ISNULL([H_発注F].[食種名], '') AS [食種名]"
    xSql = xSql & ",ISNULL([H_発注F].[提供時間CD], 0) AS [提供時間CD]"
    xSql = xSql & ",'' AS [提供時間名称]"
    xSql = xSql & ",ISNULL([H_発注F].[料理名], '') AS [料理名]"
    xSql = xSql & ",ISNULL([M_企業食材].[自社管理項目], '') AS [自社管理項目]"
    xSql = xSql & ",ISNULL([H_発注F].[実施日], '') AS [検索時実施日]"
    xSql = xSql & ",ISNULL([H_発注F].[食種名], '') AS [検索時食種名]"
    xSql = xSql & ",ISNULL([H_発注F].[提供時間CD], 0) AS [検索時提供時間CD]"
    xSql = xSql & ",ISNULL([H_発注F].[料理名], '') AS [検索時料理名]"
    xSql = xSql & ",ISNULL([H_発注F].[摘要文言], '') AS [検索時摘要文言]"
    xSql = xSql & " FROM [WH_発注入力更新2014] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [H_発注F] WITH(NOLOCK)"
    xSql = xSql & " ON [H_発注F].[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND [H_発注F].[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND [H_発注F].[部門CD] = 0"
    xSql = xSql & " AND [H_発注F].[仕入先CD] = [WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & " AND [H_発注F].[納品日] = [WH_発注入力更新2014].[納品日]"
    xSql = xSql & " AND [H_発注F].[科目CD] = 0"
    xSql = xSql & " AND [H_発注F].[企業食材CD] = [WH_発注入力更新2014].[食材CD]"
    xSql = xSql & " AND [H_発注F].[発注締ﾌﾗｸﾞ] = 0"
    xSql = xSql & " AND [H_発注F].[発注数量] > 0"
    xSql = xSql & " AND [H_発注F].[配送ﾊﾟﾀｰﾝCD] = [WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業食材].[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [WH_発注入力更新2014].[食材CD]"
    xSql = xSql & " WHERE [WH_発注入力更新2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_INSERT(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_INSERT = True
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


Function afInsertWork_UPDATE()
'************************************************************************
'*  関数名      : Function afInsertWork_UPDATE
'*  機能概要    : ワークテーブル[WH_発注入力更新ソフメリ対応]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_UPDATE = False
    
    Set xParameterList = New ParameterList
    'SQL文(発注締済)
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新ソフメリ対応] SET"
    xSql = xSql & " [発注締済量] = ISNULL(発注締済.発注数量, 0)"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[発注締ﾌﾗｸﾞ]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",SUM([発注数量]) AS 発注数量"
    xSql = xSql & " FROM [H_発注F]"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[発注締ﾌﾗｸﾞ]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ") AS 発注締済"
    xSql = xSql & " WHERE [WH_発注入力更新ソフメリ対応].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[サーバー名] = ?"
    xSql = xSql & " AND 発注締済.[企業CD] = [WH_発注入力更新ソフメリ対応].[企業CD]"
    xSql = xSql & " AND 発注締済.[店舗CD] = [WH_発注入力更新ソフメリ対応].[店舗CD]"
    xSql = xSql & " AND 発注締済.[部門CD] = 0"
    xSql = xSql & " AND 発注締済.[仕入先CD] = [WH_発注入力更新ソフメリ対応].[仕入先CD]"
    xSql = xSql & " AND 発注締済.[納品日] = [WH_発注入力更新ソフメリ対応].[納品日]"
    xSql = xSql & " AND 発注締済.[科目CD] = 0"
    xSql = xSql & " AND 発注締済.[企業食材CD] = [WH_発注入力更新ソフメリ対応].[食材CD]"
    xSql = xSql & " AND 発注締済.[発注締ﾌﾗｸﾞ] = 1"
    xSql = xSql & " AND 発注締済.[配送ﾊﾟﾀｰﾝCD] = [WH_発注入力更新ソフメリ対応].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & " AND 発注締済.[実施日] = [WH_発注入力更新ソフメリ対応].[実施日]"
    xSql = xSql & " AND 発注締済.[食種名] = [WH_発注入力更新ソフメリ対応].[食種名]"
    xSql = xSql & " AND 発注締済.[提供時間CD] = [WH_発注入力更新ソフメリ対応].[提供時間CD]"
    xSql = xSql & " AND 発注締済.[料理名] = [WH_発注入力更新ソフメリ対応].[料理名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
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
    
    
    'SQL文(提供時間名称)
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新ソフメリ対応] SET"
    xSql = xSql & " [提供時間名称] = ISNULL([MNT_提供時間].[提供時間名称], '')"
    xSql = xSql & " FROM [MNT_提供時間]"
    xSql = xSql & " WHERE [WH_発注入力更新ソフメリ対応].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[サーバー名] = ?"
    xSql = xSql & " AND [MNT_提供時間].[企業CD] = [WH_発注入力更新ソフメリ対応].[企業CD]"
    xSql = xSql & " AND [MNT_提供時間].[提供時間CD] = [WH_発注入力更新ソフメリ対応].[提供時間CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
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
    Set xParameterList = Nothing
    
    afInsertWork_UPDATE = True
    
End Function


Function afDeleteWork_NoData()
'************************************************************************
'*  関数名      : Function afDeleteWork_NoData
'*  機能概要    : 発注済み検索対象外レコードの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    If apstrKensakuType <> "imgCmdOrderEnteredSearch" Then
        afDeleteWork_NoData = True
        Exit Function
    End If
    
    afDeleteWork_NoData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注入力更新ソフメリ対応] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [検索時発注量] = 0"
    xSql = xSql & " AND [発注締済量] = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_NoData(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_NoData = True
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSortSQL
    Dim xIdx
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示順SQLを取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [表示順SQL]"
    xSql = xSql & " FROM [MNT_発注入力表示順] WITH(NOLOCK)"
    xSql = xSql & " WHERE [表示順CD] = ?"
    Call xParameterList.AddNumeric(aplngSortOrder, 2, 0)    '表示順CD, numeric(2, 00)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xSortSQL = xDBResult.FirstData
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
    
    
    'SQL文(画面表示用データを取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ワーク.[食材CD]"        '0
    xSql = xSql & ",ワーク.[食材名]"        '1
    xSql = xSql & ",ワーク.[規格]"          '2
    xSql = xSql & ",ワーク.[発注量]"        '3
    xSql = xSql & ",ワーク.[小数発注]"      '4
    xSql = xSql & ",ワーク.[更新ﾌﾗｸﾞ]"      '5
    xSql = xSql & ",ワーク.[摘要更新ﾌﾗｸﾞ]"  '6
    xSql = xSql & ",ワーク.[発注単位]"      '7
    xSql = xSql & ",ワーク.[入数]"          '8
    xSql = xSql & ",ワーク.[納品日]"        '9
    xSql = xSql & ",ワーク.[発注単価]"      '10
    xSql = xSql & ",ワーク.[単価]"          '11
    xSql = xSql & ",ワーク.[金額]"          '12
    xSql = xSql & ",ワーク.[自社管理項目]"  '13
    xSql = xSql & ",ワーク.[実施日]"        '14
    xSql = xSql & ",ワーク.[提供時間CD]"    '15
    xSql = xSql & ",ワーク.[提供時間名称]"  '16
    xSql = xSql & ",ワーク.[食種名]"        '17
    xSql = xSql & ",ワーク.[料理名]"        '18
    xSql = xSql & ",ワーク.[発注締済量]"    '19
    xSql = xSql & ",ワーク.[仕入先CD]"      '20
    xSql = xSql & ",ワーク.[仕入先名]"      '21
    xSql = xSql & ",ワーク.[大分類CD]"      '22
    xSql = xSql & ",ワーク.[大分類名]"      '23
    xSql = xSql & ",ワーク.[検索時発注量]"  '24
    xSql = xSql & ",ワーク.[発注量制限数]"  '25
    xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応] AS ワーク WITH(NOLOCK)"
    xSql = xSql & " WHERE ワーク.[SESSIONID] = ?"
    xSql = xSql & " AND ワーク.[作成日時] = ?"
    xSql = xSql & " AND ワーク.[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " ORDER BY"
    xSql = xSql & " " & xSortSQL
    xSql = xSql & ",[提供時間CD]"   'xSortSQL以降はkensakuLoad_detailLayer.aspのafInsertDetailWork_detailLayer()の[行番号]と同じ並び順
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[実施日]"
    
    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)", aplngPageHoukou, aplngDisplayCount, aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "NO_DATA:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case SQL_DATA_DEL
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_DEL:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NG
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
    xSql = xSql & " CASE WHEN [更新ﾌﾗｸﾞ] = 1 Or [摘要更新ﾌﾗｸﾞ] = 1 THEN 1 ELSE 0 END AS 未更新有無 "
    xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " ORDER BY"
    xSql = xSql & " " & xSortSQL
    xSql = xSql & ",[提供時間CD]"   'xSortSQL以降はkensakuLoad_detailLayer.aspのafInsertDetailWork_detailLayer()の[行番号]と同じ並び順
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[実施日]"
    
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xCurrentPage        '現在ページ
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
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
<div id="divMeisai_Main" class="clearfix">
    <table id="tblMeisai_Meisai" class="tbl_radius tbl_shadow tbl_border left">
    <%
    '明細表の明細行（スクロール）
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
    %>
    </table>
</div>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="strKensakuType"        value="<% cwStr(apstrKensakuType) %>" />
<input type="hidden" id="hidSortOrder"          value="<% cwStr(aplngSortOrder) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="lngRcdNumber"          value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="hidMaxRowIdx"          value="<% cwStr(UBound(apMeisaiDBResult.RecordTbl, 2)) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
<table id="tblMeisai_Header" class="tbl_radius tbl_shadow tbl_border left" style="width:100%;">
<tr>
    <td class="cell_header cell_center meisai_ShokuzaiNameKikaku">
            食材名【規格】
    </td>
    <td class="cell_header cell_center meisai_HacchuAmount">
            発注量
    </td>
    <td class="cell_header cell_center meisai_HacchuTani">
        発注単位
    </td>
    <td class="cell_header cell_center meisai_HacchuIrisu">
        入数
    </td>
    <td class="cell_header cell_center meisai_NouhinDate">
        納品日
    </td>
    <td class="cell_header cell_center meisai_HacchuTanka">
        単価
    </td>
    <td class="cell_header cell_center meisai_Kingaku">
        金額
    </td>
    <td class="cell_header cell_center meisai_MakerName">
        メーカー名
    </td>
    <td class="cell_header cell_center meisai_Detail">
        設定
    </td>
    <td class="cell_header cell_center meisai_JisshiDate">
        実施日
    </td>
    <td class="cell_header cell_center meisai_TeikyoTime">
        提供時間
    </td>
    <td class="cell_header cell_center meisai_EatingKind">
        食種
    </td>
    <td class="cell_header cell_center meisai_MenuName">
        料理名
    </td>
    <td class="cell_header cell_center meisai_ShimeZumiAmount">
        発注締済量
    </td>
    <td class="cell_header cell_center meisai_ShiiresakiName">
        仕入先名
    </td>
    <td class="cell_header cell_center meisai_DaiBunruiName">
        大分類名
    </td>
    <td class="cell_header cell_center meisai_ShokuzaiCd">
        食材コード
    </td>
</tr>
</table>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.7 【保守対応】発注数量が0.5以下の場合に空白で表示されてしまう不具合修正(help-1249) by 末永
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'************************************************************************
    Const X_IDX_SHOKUZAI_CD         = 0  '食材CD
    Const X_IDX_SHOKUZAI_NAME       = 1  '食材名
    Const X_IDX_KIKAKU              = 2  '規格
    Const X_IDX_HACCHU_AMOUNT       = 3  '発注量
    Const X_IDX_DECIMAL_HACCHU      = 4  '小数発注
    Const X_IDX_UPDATE_FLAG         = 5  '更新ﾌﾗｸﾞ
    Const X_IDX_TEKIYOU_UPDATE_FLAG = 6  '摘要更新ﾌﾗｸﾞ
    Const X_IDX_HACCHU_TANI         = 7  '発注単位
    Const X_IDX_HACCHU_IRISU        = 8  '入数
    Const X_IDX_NOUHIN_DATE         = 9  '納品日
    Const X_IDX_TANKA               = 11 '単価
    Const X_IDX_KINGAKU             = 12 '金額
    Const X_IDX_MAKER_NAME          = 13 '自社管理項目(メーカー名)
    Const X_IDX_JISSHI_DATE         = 14 '実施日
    Const X_IDX_TEIKYO_TIME_CD      = 15 '提供時間CD
    Const X_IDX_TEIKYO_TIME_NAME    = 16 '提供時間名称
    Const X_IDX_EATING_KIND         = 17 '食種名
    Const X_IDX_MENU_NAME           = 18 '料理名
    Const X_IDX_SHIME_ZUMI_AMOUNT   = 19 '発注締済量
    Const X_IDX_SHIIRESAKI_CD       = 20 '仕入先CD
    Const X_IDX_SHIIRESAKI_NAME     = 21 '仕入先名
    Const X_IDX_DAIBUNRUI_NAME      = 23 '大分類名
    Dim xCellFieldClass
    Dim xVisibilityOfNotUpdated
    Dim xTextValue
    xCellFieldClass = cfIIf(vIdx Mod 2 = 0, "cell_field", "cell_field_odd")
    xVisibilityOfNotUpdated = cfIIf(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_UPDATE_FLAG, vIdx), 0) + cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_TEKIYOU_UPDATE_FLAG, vIdx), 0) > 0, "visible", "hidden")
    xTextValue = cfIIf(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, vIdx), 0) = 0, "", apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, vIdx))
%>
<tr>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_ShokuzaiNameKikaku">
        <%
            cwStr(apMeisaiDBResult.RecordTbl(X_IDX_SHOKUZAI_NAME, vIdx))
            If apMeisaiDBResult.RecordTbl(X_IDX_KIKAKU, vIdx) <> "" Then
                cwStr("【" & apMeisaiDBResult.RecordTbl(X_IDX_KIKAKU, vIdx) & "】")
            End If
        %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_HacchuAmount">
        <span class="notUpdated" id="idNotUpdated_<% cwStr(vIdx) %>" style="visibility:<% cwStr(xVisibilityOfNotUpdated) %>">＊</span>
        <input type="text" id="curHacchuAmount_<% cwStr(vIdx) %>" class="txtNum8 curHacchuAmount"
         maxlength="<% cwStr(cfIIf(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_DECIMAL_HACCHU, vIdx), 0) = 1, 9, 7)) %>"
         value="<% cwStr(xTextValue) %>" />
        <%'納品日、食材CD、仕入先CD、食種名、提供時間CD、料理名、実施日'%>
        <input type="hidden" id="strNouhinDate_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_NOUHIN_DATE, vIdx)) %>" />
        <input type="hidden" id="strShokuzaiCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_SHOKUZAI_CD, vIdx)) %>" />
        <input type="hidden" id="lngShiiresakiCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_SHIIRESAKI_CD, vIdx)) %>" />
        <input type="hidden" id="strEatingKind_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_EATING_KIND, vIdx)) %>" />
        <input type="hidden" id="lngTeikyoTimeCd_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TEIKYO_TIME_CD, vIdx)) %>" />
        <input type="hidden" id="strMenuName_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_MENU_NAME, vIdx)) %>" />
        <input type="hidden" id="strJisshiDate_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_JISSHI_DATE, vIdx)) %>" />
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_HacchuTani">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_TANI, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_HacchuIrisu">
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_IRISU, vIdx), 0)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_NouhinDate">
        <% cwStr(Right(apMeisaiDBResult.RecordTbl(X_IDX_NOUHIN_DATE, vIdx), 5)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_HacchuTanka">
        <% cwStr(cfFormatCommaNumberTrimZero(apMeisaiDBResult.RecordTbl(X_IDX_TANKA, vIdx), 2)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_Kingaku" id="idKingaku_<% cwStr(vIdx) %>">
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(X_IDX_KINGAKU, vIdx), 0)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_MakerName">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_MAKER_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_Detail">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_DETAIL) %>" id="imgShowDetailLayer_<% cwStr(vIdx) %>" class="img_button imgShowDetailLayer" alt="詳細" title="詳細" />
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_center meisai_JisshiDate">
        <% cwStr(Right(apMeisaiDBResult.RecordTbl(X_IDX_JISSHI_DATE, vIdx), 5)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_TeikyoTime">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TEIKYO_TIME_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_EatingKind">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_EATING_KIND, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_MenuName">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_MENU_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_right meisai_ShimeZumiAmount">
        <% cwStr(cfFormatCommaNumber(apMeisaiDBResult.RecordTbl(X_IDX_SHIME_ZUMI_AMOUNT, vIdx), 0)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_ShiiresakiName">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_SHIIRESAKI_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_DaiBunruiName">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_DAIBUNRUI_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xCellFieldClass) %> cell_left meisai_ShokuzaiCd">
        <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_SHOKUZAI_CD, vIdx)) %>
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Const X_IDX_HACCHU_AMOUNT       = 3  '発注量
    Const X_IDX_HACCHU_TANKA        = 10 '発注単価
    Const X_IDX_KINGAKU             = 12 '金額
    Const X_IDX_DECIMAL_HACCHU      = 4  '小数発注
    Const X_IDX_TEKIYOU_UPDATE_FLAG = 6  '摘要更新ﾌﾗｸﾞ
    Const X_IDX_DEFAULT_AMOUNT      = 24 '検索時発注量
    Const X_IDX_HACCHU_LIMIT_AMOUNT = 25 '発注量制限数
    Dim xIdx
    Response.Write "{" & afWrapStr("lngMaxRowIdx")  & ":" & afWrapVal(UBound(apMeisaiDBResult.RecordTbl, 2))
    Response.Write "," & afWrapStr("arrRecords")    & ":"
    Response.Write "["
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        If xIdx > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("HacchuAmount")  & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("HacchuTanka")   & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_TANKA, xIdx), 0))
        Response.Write "," & afWrapStr("Kingaku")       & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_KINGAKU, xIdx), 0))
        Response.Write "," & afWrapStr("DecimalHacchu") & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_DECIMAL_HACCHU, xIdx), 0))
        Response.Write "," & afWrapStr("TekiyouUpdate") & ":" & afWrapVal(cfTryCLng(apMeisaiDBResult.RecordTbl(X_IDX_TEKIYOU_UPDATE_FLAG, xIdx), 0))
        Response.Write "," & afWrapStr("DefaultAmount") & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_DEFAULT_AMOUNT, xIdx), 0))
        Response.Write "," & afWrapStr("LimitAmount")   & ":" & afWrapVal(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_LIMIT_AMOUNT, xIdx), 0))
        Response.Write "}"
    Next
    Response.Write "]"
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidMaxHacchuCount"     value="<% cwStr(aplngMaxHacchuCount) %>" />
<%  
End Sub
%>
