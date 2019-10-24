<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : descriptionLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    '検索結果のSQLでとってくる項目の順番
    Const IDX_DATA_KUBUN            = 0              'データ区分（１：企業、２：業態、３：店舗）
    Const IDX_KIGYO_CD              = 1              '企業コード
    Const IDX_KIGYO_NAME            = 2              '企業時表示名「企業共通」
    Const IDX_KIGYO_PATTERN1        = 3              '企業パターン１設定有無
    Const IDX_KIGYO_PATTERN2        = 4              '企業パターン２設定有無
    Const IDX_KIGYO_COPY            = 5              '企業の複写ボタン使用有無
    Const IDX_GYOTAI_CD             = 6              '業態コード
    Const IDX_GYOTAI_NAME           = 7              '業態時表示名「○○業態共通」
    Const IDX_GYOTAI_PATTERN1       = 8              '業態パターン１設定有無
    Const IDX_GYOTAI_PATTERN2       = 9              '業態パターン２設定有無
    Const IDX_GYOTAI_COPY           = 10             '業態の複写ボタン使用有無
    Const IDX_TENPO_CD              = 11             '店舗コード
    Const IDX_TENPO_NAME            = 12             '店舗時表示名
    Const IDX_TENPO_PATTERN1        = 13             '店舗パターン１設定有無
    Const IDX_TENPO_PATTERN2        = 14             '店舗パターン２設定有無
    Const IDX_TENPO_COPY            = 15             '店舗の複写ボタン使用有無
    Const IDX_ROW_NUMBER            = 16             '行数（１からの連番）
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngPrototypeAmount        = apRequestDataMap.GetLng("lngPrototypeAmount", 0)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
    
    apintSetupRadio             = apRequestDataMap.GetInt("hidSetupRadio", P_CON_SETUP_RADIO_ALL)

    '※ドキュメントモードをIE5にしたらなんかBOOLでとれなくなったので、文字列扱い…
    apbolCheckKigyoKyotsu       = apRequestDataMap.GetStr("hidKigyoKyotsu")
    apbolCheckGyotaiKyotsu      = apRequestDataMap.GetStr("hidGyotaiKyotsu")
    apbolCheckTenpoKobetsu      = apRequestDataMap.GetStr("hidTenpoKobetsu")

    apstrSelectedGyotai         = apRequestDataMap.GetStr("hidGyotaiSelector")
    apstrSelectedTenpo          = apRequestDataMap.GetStr("hidTenpo")
    apstrSelectedGyotaiName     = apRequestDataMap.GetStr("hidGyotaiSelectorName")
    apstrSelectedTenpoName      = apRequestDataMap.GetStr("hidTenpoName")

    Dim apintMode            'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim apintTenpoKubun      '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim aplngSelKigyoCd      '選択企業CD

    apintMode                    = apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
    aplngLogonKigyoCd            = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCd", 0)
    apstrLogonUserId             = apRequestDataMap.GetStr("idSelect_Common_LogonUserId")
    apintTenpoKubun              = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun", 9)
    apstrKitenDay                = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngSelKigyoCd              = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCode", 0)

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    Dim xSql
    Dim xSqlCount
    Dim xSelect
    Dim xstrCondition
    Dim xstrConditionTenpo          '店舗コードの検索条件を指定する際のINのカッコ内文字列（置き換え前：?の羅列）
    Dim xstrOrderby
    
    Dim xKigyoSelect
    Dim xGyotaiSelect
    Dim xTenpoSelect
    
    Dim xSelectTmp
    

    afGetWorkDataList = False
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    Set xParameterList = New ParameterList
    
    '●並び順（ORDER BY）の作成（※ROW_NUMBER使用のためSELECT句作成より先にやる）
    xstrOrderby = ""
    if apbolCheckKigyoKyotsu = "true" then
        xstrOrderby = xstrOrderby & " 企業CD ASC "
    end if
    if apbolCheckGyotaiKyotsu = "true" then
        if xstrOrderby <> "" then
            xstrOrderby = xstrOrderby & ", "
        end if 
        xstrOrderby = xstrOrderby & " 業態CD ASC "
    end if
    if apbolCheckTenpoKobetsu = "true" then
        if xstrOrderby <> "" then
            xstrOrderby = xstrOrderby & ", "
        end if 
        xstrOrderby = xstrOrderby & " 店舗CD ASC "
    end if
    xstrOrderby = " ORDER BY " & xstrOrderby

    
    '●企業共通のSQL
    If apbolCheckKigyoKyotsu = "true" then
        xKigyoSelect = ""
        '第3引数「0（Main側）」で企業検索呼び出し
        If Not (afCreateSql_KigyoSearch(xKigyoSelect, xParameterList, 0)) then
            Exit Function
        End If
        xSelect = xSelect & xKigyoSelect
    End if
    
    '●業態共通のSQL
    if apbolCheckGyotaiKyotsu = "true" then
        if xSelect <> "" then
            xSelect = xSelect & " UNION ALL "
        end if 

        xGyotaiSelect = ""
        '第3引数「0（Main側）」で業態検索呼び出し
        If Not (afCreateSql_GyotaiSearch(xGyotaiSelect, xParameterList, 0)) then
            Set xParameterList = Nothing
            Exit Function
        End If
        
        xKigyoSelect = ""
        '第3引数「1（Sub側）」で企業検索呼び出し
        If Not (afCreateSql_KigyoSearch(xKigyoSelect, xParameterList, 1)) then
            Set xParameterList = Nothing
            Exit Function
        End If
        
        '企業、業態からそれぞれ必要なものを選んでSELECT
        xSelectTmp = " SELECT "
        xSelectTmp = xSelectTmp & "   TMP_業態.ﾃﾞｰﾀ区分 "
        xSelectTmp = xSelectTmp & " , TMP_業態.企業CD "
        xSelectTmp = xSelectTmp & " , TMP_業態.企業名称"
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_企業.企業ﾊﾟﾀｰﾝ1存在, -1) AS 企業ﾊﾟﾀｰﾝ1存在 "
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_企業.企業ﾊﾟﾀｰﾝ2存在, -1) AS 企業ﾊﾟﾀｰﾝ2存在 "
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_企業.企業複写ﾌﾗｸﾞ  ,  0) AS 企業複写ﾌﾗｸﾞ   "
        xSelectTmp = xSelectTmp & " , TMP_業態.業態CD "
        xSelectTmp = xSelectTmp & " , TMP_業態.業態名称"
        xSelectTmp = xSelectTmp & " , TMP_業態.業態ﾊﾟﾀｰﾝ1存在"
        xSelectTmp = xSelectTmp & " , TMP_業態.業態ﾊﾟﾀｰﾝ2存在"
        xSelectTmp = xSelectTmp & " , TMP_業態.業態複写ﾌﾗｸﾞ"
        xSelectTmp = xSelectTmp & " , TMP_業態.店舗CD "
        xSelectTmp = xSelectTmp & " , TMP_業態.店舗名称"
        xSelectTmp = xSelectTmp & " , TMP_業態.店舗ﾊﾟﾀｰﾝ1存在"
        xSelectTmp = xSelectTmp & " , TMP_業態.店舗ﾊﾟﾀｰﾝ2存在"
        xSelectTmp = xSelectTmp & " , TMP_業態.店舗複写ﾌﾗｸﾞ"
        xSelectTmp = xSelectTmp & " FROM      ( " & xGyotaiSelect & " ) AS TMP_業態 "
        xSelectTmp = xSelectTmp & " LEFT JOIN ( " & xKigyoSelect  & " ) AS TMP_企業 "
        xSelectTmp = xSelectTmp & " ON TMP_業態.企業CD = TMP_企業.企業CD "
        
        xSelect = xSelect & xSelectTmp

    end if

    '●店舗個別のSQL
    if apbolCheckTenpoKobetsu = "true" then
        if xSelect <> "" then
            xSelect = xSelect & " UNION ALL "
        end if 

        xTenpoSelect = ""
        If Not (afCreateSql_TenpoSearch(xTenpoSelect, xParameterList)) then
            Exit Function
        End If
        
        xGyotaiSelect = ""
        '第3引数「1（Sub側）」で業態検索呼び出し
        If Not (afCreateSql_GyotaiSearch(xGyotaiSelect, xParameterList, 1)) then
            Exit Function
        End If

        xKigyoSelect = ""
        '第3引数「1（Sub側）」で企業検索呼び出し
        If Not (afCreateSql_KigyoSearch(xKigyoSelect, xParameterList, 1)) then
            Exit Function
        End If

        '企業、業態からそれぞれ必要なものを選んでSELECT
        xSelectTmp = " SELECT "
        xSelectTmp = xSelectTmp & "   TMP_店舗.ﾃﾞｰﾀ区分 "
        xSelectTmp = xSelectTmp & " , TMP_店舗.企業CD "
        xSelectTmp = xSelectTmp & " , TMP_店舗.企業名称"
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_企業.企業ﾊﾟﾀｰﾝ1存在, -1) AS 企業ﾊﾟﾀｰﾝ1存在 "
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_企業.企業ﾊﾟﾀｰﾝ2存在, -1) AS 企業ﾊﾟﾀｰﾝ2存在 "
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_企業.企業複写ﾌﾗｸﾞ  ,  0) AS 企業複写ﾌﾗｸﾞ   "
        xSelectTmp = xSelectTmp & " , TMP_店舗.業態CD "
        xSelectTmp = xSelectTmp & " , TMP_店舗.業態名称"
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_業態.業態ﾊﾟﾀｰﾝ1存在, -1) AS 業態ﾊﾟﾀｰﾝ1存在 "
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_業態.業態ﾊﾟﾀｰﾝ2存在, -1) AS 業態ﾊﾟﾀｰﾝ2存在 "
        xSelectTmp = xSelectTmp & " , ISNULL(TMP_業態.業態複写ﾌﾗｸﾞ  ,  0) AS 業態複写ﾌﾗｸﾞ   "
        xSelectTmp = xSelectTmp & " , TMP_店舗.店舗CD "
        xSelectTmp = xSelectTmp & " , TMP_店舗.店舗名称"
        xSelectTmp = xSelectTmp & " , TMP_店舗.店舗ﾊﾟﾀｰﾝ1存在"
        xSelectTmp = xSelectTmp & " , TMP_店舗.店舗ﾊﾟﾀｰﾝ2存在"
        xSelectTmp = xSelectTmp & " , TMP_店舗.店舗複写ﾌﾗｸﾞ"
        xSelectTmp = xSelectTmp & " FROM      ( " & xTenpoSelect  & " ) AS TMP_店舗 "
        xSelectTmp = xSelectTmp & " LEFT JOIN ( " & xGyotaiSelect & " ) AS TMP_業態 "
        xSelectTmp = xSelectTmp & " ON TMP_店舗.業態CD = TMP_業態.業態CD "
        xSelectTmp = xSelectTmp & " LEFT JOIN ( " & xKigyoSelect  & " ) AS TMP_企業 "
        xSelectTmp = xSelectTmp & " ON TMP_店舗.企業CD = TMP_企業.企業CD "

        xSelect = xSelect & xSelectTmp

    end if 

    '（１）COUNT(*)による件数カウント（全体件数を求めるため、ROW_NUMBERは意識しない）
    xSqlCount = "SELECT COUNT(*) FROM (" & xSelect & ") TBL2 "
    Select Case cfGetSearchData_Param(xSqlCount, xParameterList, xTemp, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select
    
    '（２）ROW_NUMBERによる絞込み（ROW_NUMBERを使うことで、画面に表示する行数のみに絞り込む）
    xSql = "SELECT * FROM ( SELECT * , ROW_NUMBER() OVER(" & xstrOrderby & ") AS 行番号 FROM ( " & xSelect & ") TBL1 ) TBL2 WHERE 行番号 BETWEEN ? AND ? " & xstrOrderby
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
    End Select
    xParameterList.Clear()
    
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Function afCreateSql_KigyoSearch(ByRef rSql, ByRef rParameterList, ByVal vMainSub)
'************************************************************************
'*  関数名      : Sub afCreateSql_KigyoSearch()
'*  機能概要    : 企業分のSELECT
'*  引数        : ByRef rSql          ：作成SQL
'*              : ByRef rParameterList：条件設定オブジェクト
'*              : ByVal vMainSub      ：0:Main, 1:Sub (LEFTJOINに使われる場合がSub)
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xStrCondition
    
    afCreateSql_KigyoSearch = false
    
    rSql = rSql & " SELECT "
    rSql = rSql & "     " & P_CON_DATA_KUBUN_KIGYO & " AS ﾃﾞｰﾀ区分 "
    rSql = rSql & "   , 企業元ﾃｰﾌﾞﾙ.企業CD "
    rSql = rSql & "   , '企業共通' AS 企業名称 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD, -1) AS 企業ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD, -1) AS 企業ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , CASE  "
    rSql = rSql & "       WHEN ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL THEN 1 "
    rSql = rSql & "       ELSE 0 "
    rSql = rSql & "     END AS 企業複写ﾌﾗｸﾞ "
    rSql = rSql & "   , 0 AS  業態CD "
    rSql = rSql & "   , '' AS 業態名称 "
    rSql = rSql & "   , -1 AS 業態ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , -1 AS 業態ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , 0 AS  業態複写ﾌﾗｸﾞ "
    rSql = rSql & "   , 0 AS  店舗CD  "
    rSql = rSql & "   , '' AS 店舗名称 "
    rSql = rSql & "   , -1 AS 店舗ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , -1 AS 店舗ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , 0 AS  店舗複写ﾌﾗｸﾞ "
    rSql = rSql & " FROM (SELECT ? AS 企業CD ) AS 企業元ﾃｰﾌﾞﾙ "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    rSql = rSql & "   LEFT JOIN "
    rSql = rSql & "     (SELECT TOP 1 * FROM M_営業日報_明細設定 WITH(NOLOCK) WHERE ﾊﾟﾀｰﾝCD = 1 AND 企業CD = ? ) AS ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    rSql = rSql & "     ON  企業元ﾃｰﾌﾞﾙ.企業CD = ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD "
    rSql = rSql & "     AND ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.業態CD = 0 "
    rSql = rSql & "     AND ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.店舗CD = 0 "
    rSql = rSql & "   LEFT JOIN  "
    rSql = rSql & "     (SELECT TOP 1 * FROM M_営業日報_明細設定 WITH(NOLOCK) WHERE ﾊﾟﾀｰﾝCD = 2 AND 企業CD = ? ) AS ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    rSql = rSql & "     ON  企業元ﾃｰﾌﾞﾙ.企業CD = ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD "
    rSql = rSql & "     AND ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.業態CD = 0 "
    rSql = rSql & "     AND ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.店舗CD = 0 "

    xstrCondition = " WHERE "
    xstrCondition = xstrCondition & " 企業元ﾃｰﾌﾞﾙ.企業CD = ? "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)

    '選択された「設定」により条件作成
    'LEFTJOINでない、メイン時の抽出時のみ付加
    if vMainSub = 0 then
        if (apintSetupRadio = CInt(P_CON_SETUP_RADIO_FINISHED)) then
            if xstrCondition = "" then
            else
                xstrCondition = xstrCondition & " AND "
            end if 
            '設定済み
            xstrCondition = xstrCondition & " (ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL) "
        elseif (apintSetupRadio = CInt(P_CON_SETUP_RADIO_NOTSET)) then
            if xstrCondition = "" then
            else
                xstrCondition = xstrCondition & " AND "
            end if 
            '未設定
            xstrCondition = xstrCondition & " (ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NULL AND ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NULL) "
        else
            '設定なし（すべて）
        end if
    end if
    
    rSql = rSql & xstrCondition

    afCreateSql_KigyoSearch = true

End Function


Function afCreateSql_GyotaiSearch(ByRef rSql, ByRef rParameterList, ByVal vMainSub)
'************************************************************************
'*  関数名      : Sub afCreateSql_GyotaiSearch()
'*  機能概要    : 業態分のSELECT
'*  引数        : ByRef rSql          ：作成SQL
'*              : ByRef rParameterList：条件設定オブジェクト
'*              : ByVal vMainSub      ：0:Main, 1:Sub (LEFTJOINに使われる場合がSub)
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xStrCondition
    Dim xstrConditionTenpo
    Dim xIdx
    Dim xTenpoList
    
    afCreateSql_GyotaiSearch = false

    rSql = rSql & " SELECT "
    rSql = rSql & "     " & P_CON_DATA_KUBUN_GYOTAI & " AS ﾃﾞｰﾀ区分 "
    rSql = rSql & "   , M_業態.企業CD "
    rSql = rSql & "   , '企業共通' AS 企業名称 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD, -1) AS 企業ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD, -1) AS 企業ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , CASE  "
    rSql = rSql & "       WHEN ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL THEN 1 "
    rSql = rSql & "       ELSE 0 "
    rSql = rSql & "     END AS 企業複写ﾌﾗｸﾞ "
    rSql = rSql & "   , M_業態.業態CD "
    rSql = rSql & "   , M_業態.業態名称 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.業態CD, -1) AS 業態ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.業態CD, -1) AS 業態ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , CASE  "
    rSql = rSql & "       WHEN ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.業態CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.業態CD IS NOT NULL THEN 1 "
    rSql = rSql & "       ELSE 0 "
    rSql = rSql & "     END AS 業態複写ﾌﾗｸﾞ "
    rSql = rSql & "   , 0 AS  店舗CD  "
    rSql = rSql & "   , '' AS 店舗名称 "
    rSql = rSql & "   , -1 AS 店舗ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , -1 AS 店舗ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , 0 AS  店舗複写ﾌﾗｸﾞ "
    rSql = rSql & " FROM M_業態 WITH(NOLOCK)"
    rSql = rSql & "   LEFT JOIN "
    rSql = rSql & "     (SELECT 企業CD, 業態CD, MIN(店舗CD) AS 店舗CD FROM M_営業日報_明細設定 WITH(NOLOCK) WHERE ﾊﾟﾀｰﾝCD = 1 AND 企業CD = ? GROUP BY 企業CD, 業態CD) AS ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    rSql = rSql & "     ON  M_業態.企業CD = ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD "
    rSql = rSql & "     AND M_業態.業態CD = ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.業態CD "
    rSql = rSql & "     AND ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.店舗CD = 0 "
    rSql = rSql & "   LEFT JOIN  "
    rSql = rSql & "     (SELECT 企業CD, 業態CD, MIN(店舗CD) AS 店舗CD FROM M_営業日報_明細設定 WITH(NOLOCK) WHERE ﾊﾟﾀｰﾝCD = 2 AND 企業CD = ? GROUP BY 企業CD, 業態CD) AS ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    rSql = rSql & "     ON  M_業態.企業CD = ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD "
    rSql = rSql & "     AND M_業態.業態CD = ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.業態CD "
    rSql = rSql & "     AND ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.店舗CD = 0 "
    rSql = rSql & " WHERE "
    rSql = rSql & "   EXISTS "
    rSql = rSql & "   (SELECT * FROM [M_店舗] WITH(NOLOCK)"
    rSql = rSql & "    WHERE [M_店舗].[企業CD] = [M_業態].[企業CD]"
    rSql = rSql & "    AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
    rSql = rSql & "    AND EXISTS "
    rSql = rSql & "    (SELECT * FROM ("
    rSql = rSql &       cfGetSelectedTenpoSubQuery_Param(apintMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKubun, apstrKitenDay, aplngSelKigyoCd, "0", rParameterList)
    rSql = rSql &      ") AS WK_店舗"
    rSql = rSql & "    WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
    rSql = rSql & "    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

    '選択された「店舗」により条件追加（店舗選択の場合はその上位の業態しか出してはいけない）
    xstrConditionTenpo = ""
    xTenpoList = split(apstrSelectedTenpo,",")
    
    for xIdx = 0 to ubound(xTenpoList)
        if xTenpoList(xIdx) <> 0 then
            '店舗指定「0」は不要
            if xstrConditionTenpo = "" then
                xstrConditionTenpo = "?"
            else
                xstrConditionTenpo = xstrConditionTenpo & ",?"
            end if
        else
            '「0（設定なし）」指定の場合は、不要
            exit for
        end if
    next
    if xstrConditionTenpo <> "" then
        rSql = rSql & " AND WK_店舗.表示順 in (" & xstrConditionTenpo & ") "
        for xIdx = 0 to ubound(xTenpoList)
            if xTenpoList(xIdx) <> 0 then
                Call rParameterList.AddNumeric(xTenpoList(xIdx), 4, 0)             '店舗コード, numeric(4, 0)
            else
                '「0（設定なし）」指定の場合は、不要
                exit for
            end if
        next
    end if
    
    rSql = rSql & "  )"
    rSql = rSql & ")"

    '画面入力による条件追加
    xstrCondition = " AND "
    xstrCondition = xstrCondition & " M_業態.企業CD = ? "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    
    '選択された「業態」により条件作成（単一リストなので、未選択は考慮外）
    if apstrSelectedGyotai <> 0 then
        xstrCondition = xstrCondition & " AND M_業態.業態CD = ? "
        Call rParameterList.AddNumeric(apstrSelectedGyotai, 4, 0)              '業態コード, numeric(4, 0)
    end if



    '選択された「設定」により条件作成
    'LEFTJOINでない、メイン時の抽出時のみ付加
    if vMainSub = 0 then
        if (apintSetupRadio = CInt(P_CON_SETUP_RADIO_FINISHED)) then
            if xstrCondition = "" then
            else
                xstrCondition = xstrCondition & " AND "
            end if 
            '設定済み
            xstrCondition = xstrCondition & " (ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL) "
        elseif (apintSetupRadio = CInt(P_CON_SETUP_RADIO_NOTSET)) then
            if xstrCondition = "" then
            else
                xstrCondition = xstrCondition & " AND "
            end if 
            '未設定
            xstrCondition = xstrCondition & " (ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NULL AND ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NULL) "
        else
            '設定なし（すべて）
        end if
    end If
    
    rSql = rSql & xstrCondition

    afCreateSql_GyotaiSearch = true

End Function

Function afCreateSql_TenpoSearch(ByRef rSql, ByRef rParameterList)
'************************************************************************
'*  関数名      : Sub afCreateSql_TenpoSearch()
'*  機能概要    : 店舗分のSELECT
'*  引数        : ByRef rSql          ：作成SQL
'*              : ByRef rParameterList：条件設定オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xstrCondition
    Dim xstrConditionTenpo
    Dim xIdx
    Dim xTenpoList
    
    afCreateSql_TenpoSearch = False

    rSql = rSql & " SELECT "
    rSql = rSql & "     " & P_CON_DATA_KUBUN_TENPO & " AS ﾃﾞｰﾀ区分 "
    rSql = rSql & "   , WK_店舗.企業CD "
    rSql = rSql & "   , '企業共通' AS 企業名称 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD, -1) AS 企業ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD, -1) AS 企業ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , CASE  "
    rSql = rSql & "       WHEN ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL THEN 1 "
    rSql = rSql & "       ELSE 0 "
    rSql = rSql & "     END AS 企業複写ﾌﾗｸﾞ "
    rSql = rSql & "   , M_店舗.業態CD "
    rSql = rSql & "   , M_業態.業態名称 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.業態CD, -1) AS 業態ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.業態CD, -1) AS 業態ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , CASE  "
    rSql = rSql & "       WHEN ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.業態CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.業態CD IS NOT NULL THEN 1 "
    rSql = rSql & "       ELSE 0 "
    rSql = rSql & "     END AS 業態複写ﾌﾗｸﾞ "
    rSql = rSql & "   , WK_店舗.店舗CD "
    rSql = rSql & "   , WK_店舗.店舗名称 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.店舗CD, -1) AS 店舗ﾊﾟﾀｰﾝ1存在 "
    rSql = rSql & "   , ISNULL(ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.店舗CD, -1) AS 店舗ﾊﾟﾀｰﾝ2存在 "
    rSql = rSql & "   , CASE  "
    rSql = rSql & "       WHEN ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.店舗CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.店舗CD IS NOT NULL THEN 1 "
    rSql = rSql & "       ELSE 0 "
    rSql = rSql & "     END AS 店舗複写ﾌﾗｸﾞ "
    rSql = rSql & " FROM "
    rSql = rSql & "   ( " & cfGetSelectedTenpoSubQuery_Param(apintMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKubun, apstrKitenDay, aplngSelKigyoCd, "0", rParameterList)
    rSql = rSql & "   ) WK_店舗" 
    rSql = rSql & "   LEFT JOIN M_店舗 WITH(NOLOCK) " 
    rSql = rSql & "     ON  WK_店舗.企業CD = M_店舗.企業CD "
    rSql = rSql & "     AND WK_店舗.店舗CD = M_店舗.店舗CD "
    rSql = rSql & "   LEFT JOIN M_業態 WITH(NOLOCK) "
    rSql = rSql & "     ON  M_店舗.企業CD = M_業態.企業CD "
    rSql = rSql & "     AND M_店舗.業態CD = M_業態.業態CD "
    rSql = rSql & "   LEFT JOIN "
    rSql = rSql & "     (SELECT 企業CD, 業態CD, 店舗CD FROM M_営業日報_明細設定 WITH(NOLOCK) WHERE ﾊﾟﾀｰﾝCD = 1 AND 企業CD = ? AND 店舗CD <> 0 GROUP BY 企業CD, 業態CD, 店舗CD) AS ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    rSql = rSql & "     ON ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.店舗CD = WK_店舗.店舗CD "
    rSql = rSql & "   LEFT JOIN  "
    rSql = rSql & "     (SELECT 企業CD, 業態CD, 店舗CD FROM M_営業日報_明細設定 WITH(NOLOCK) WHERE ﾊﾟﾀｰﾝCD = 2 AND 企業CD = ? AND 店舗CD <> 0 GROUP BY 企業CD, 業態CD, 店舗CD) AS ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    rSql = rSql & "     ON ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.店舗CD = WK_店舗.店舗CD "

    '画面入力による条件追加
    xstrCondition = " WHERE "
    xstrCondition = xstrCondition & " WK_店舗.企業CD = ? "
    Call rParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)

    '選択された「業態」により条件作成（単一リストなので、未選択は考慮外）
    if apstrSelectedGyotai <> 0 then
        xstrCondition = xstrCondition & " AND M_店舗.業態CD = ? "
        Call rParameterList.AddNumeric(apstrSelectedGyotai, 4, 0)              '業態コード, numeric(4, 0)
    end if

    '選択された「店舗」により条件作成
    xstrConditionTenpo = ""
    xTenpoList = split(apstrSelectedTenpo,",")
    for xIdx = 0 to ubound(xTenpoList)
        if xTenpoList(xIdx) <> 0 then
            '店舗指定「0」は不要
            if xstrConditionTenpo = "" then
                xstrConditionTenpo = "?"
            else
                xstrConditionTenpo = xstrConditionTenpo & ",?"
            end if
        else
            '「0（設定なし）」指定の場合は、不要
            exit for
        end if
    next
    if xstrConditionTenpo <> "" then
        if xstrCondition <> "" then
            xstrCondition = xstrCondition & " AND "
        end if 
        xstrCondition = xstrCondition & " WK_店舗.表示順 in (" & xstrConditionTenpo & ") "
        for xIdx = 0 to ubound(xTenpoList)
            if xTenpoList(xIdx) <> 0 then
                Call rParameterList.AddNumeric(xTenpoList(xIdx), 4, 0)             '店舗コード, numeric(4, 0)
            else
                '「0（設定なし）」指定の場合は、不要
                exit for
            end if
        next
    end if

    '選択された「設定」により条件作成
    if (apintSetupRadio = CInt(P_CON_SETUP_RADIO_FINISHED)) then
        if xstrCondition = "" then
        else
            xstrCondition = xstrCondition & " AND "
        end if 
        '設定済み
        xstrCondition = xstrCondition & " (ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL OR ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NOT NULL) "
    elseif (apintSetupRadio = CInt(P_CON_SETUP_RADIO_NOTSET)) then
        if xstrCondition = "" then
        else
            xstrCondition = xstrCondition & " AND "
        end if 
        '未設定
        xstrCondition = xstrCondition & " (ﾊﾟﾀｰﾝ1元ﾃｰﾌﾞﾙ.企業CD IS NULL AND ﾊﾟﾀｰﾝ2元ﾃｰﾌﾞﾙ.企業CD IS NULL) "
    else
        '設定なし（すべて）
    end if

    rSql = rSql & xstrCondition

    afCreateSql_TenpoSearch = True

End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divDescriptionJyoken left" style="margin : 5px;">
        <table>
        <colgroup>
            <col width="80px">
            <col width="*">
            <col width="200px">
            <col width="80px">
            <col width="*">
            <col width="200px">
        </colgroup>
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    'ページ関連編集
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If

    '検索条件ラベル編集
    Dim xstrSetteiUnit
    Dim xstrGyotaiName
    Dim xstrTenpoName
    Dim xTenpoList
    Dim xstrSettei
    
    xstrSetteiUnit = ""
    If apbolCheckKigyoKyotsu = "true" Then
        xstrSetteiUnit = xstrSetteiUnit & "企業共通"
    End If 
    If apbolCheckGyotaiKyotsu = "true" Then
        If xstrSetteiUnit <> "" Then
            xstrSetteiUnit = xstrSetteiUnit & "、"
        End If
        xstrSetteiUnit = xstrSetteiUnit & "業態共通"
    End If 
    If apbolCheckTenpoKobetsu = "true" Then
        If xstrSetteiUnit <> "" Then
            xstrSetteiUnit = xstrSetteiUnit & "、"
        End If
        xstrSetteiUnit = xstrSetteiUnit & "店舗個別"
    End If 
    xstrGyotaiName = apstrSelectedGyotaiName
    
    xTenpoList = split(apstrSelectedTenpo,",")
    If xTenpoList(0) = 0 Then
        '店舗条件なし
        xstrTenpoName = "選択無し"
    Else
        If ubound(xTenpoList) > 0 Then
            xstrTenpoName = apstrSelectedTenpoName & "　他" & ubound(xTenpoList) & "店舗"
        else
            xstrTenpoName = apstrSelectedTenpoName
        End If
    End if 
    
    
    xstrSettei = ""
    if apintSetupRadio = cInt(P_CON_SETUP_RADIO_FINISHED) then
        xstrSettei = P_CON_SETUP_RADIONAME_FINISHED
    elseif apintSetupRadio = cInt(P_CON_SETUP_RADIO_NOTSET) then
        xstrSettei = P_CON_SETUP_RADIONAME_NOTSET
    else
        xstrSettei = P_CON_SETUP_RADIONAME_ALL
    end if
    
    'if apstrSelectedTenpoName apstrSelectedTenpo
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 0px;width:820px;">
        <table>
        <colgroup>
            <col width="80px">
            <col width="*">
            <col width="315px">
            <col width="80px">
            <col width="*">
            <col width="295px">
        </colgroup>
        <tr>
            <td>設定単位</td>
            <td>：</td>
            <td><% cwstr(xstrSetteiUnit) %></td>
            <td>業態名</td>
            <td>：</td>
            <td><% cwStr(xstrGyotaiName) %></td>
        </tr>
        <tr>
            <td>店舗名</td>
            <td>：</td>
            <td><% cwStr(xstrTenpoName) %></td>
            <td>設定</td>
            <td>：</td>
            <td><% cwStr(xstrSettei) %></td>
        </tr>
        </table>
    </div>
</div>


<br>

<table id="tblPageButtons" style="width:820px;">
<tr>
    <td width="130px">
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
        <select id="intCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If aplngRecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, apintCurrentPage)) %>><% cwStr(xIdx) %></option>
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
    <td width="260px" class="cell_right" style="padding-right: 5px">
        表示件数
        <select class="selNum3" id="intMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border" style="width:820px;">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
'企業、業態、店舗の選択および１ページの表示数をもとに、出力する行を変えながら出力
'xIdx    ：SQLで取得したレコードのカウンタ
'xPageIdx：１ページ内の出力行数
Dim xPageIdx
Dim xDataKubun
Dim xPreKigyoCd
Dim xPreGyotaiCd
If aplngRecordCnt > 0 Then
    xPreKigyoCd = 0
    xPreGyotaiCd = 0
    xPageIdx = 0
    For xIdx = 0 To aplngRecordCnt - 1
        '（１）レコードの種類判定（企業、業態、店舗）
        xDataKubun = aparrRecordTbl(IDX_DATA_KUBUN, xIdx)
        
        '（２）企業、業態、店舗いずれかのデータか判定
        If xDataKubun = 1 Then
            '●企業
            '企業は、そのまま出せばOK
            Call asCreateHtml_MeisaiSearch_TableField_Kigyo(xIdx)
            xPreKigyoCd = aparrRecordTbl(IDX_KIGYO_CD, xIdx)
        ElseIf xDataKubun = 2 Then
            '●業態
            '業態は、直前に「企業」を出すか判定（ページ先頭時）
            If (xPageIdx = 0 And apbolCheckKigyoKyotsu = "true") And (cLng(xPreKigyoCd) <> cLng(aparrRecordTbl(IDX_KIGYO_CD, xIdx))) Then
                Call asCreateHtml_MeisaiSearch_TableField_Kigyo(xIdx)
                xPreKigyoCd = aparrRecordTbl(IDX_KIGYO_CD, xIdx)
            End If
            Call asCreateHtml_MeisaiSearch_TableField_Gyotai(xIdx)
            xPreGyotaiCd = aparrRecordTbl(IDX_GYOTAI_CD, xIdx)
        Else
            '●店舗
            '店舗は、直前に「企業」「業態」をそれぞれ出すか判定（ページ先頭時）
            If (apbolCheckKigyoKyotsu = "true") And (cLng(xPreKigyoCd) <> cLng(aparrRecordTbl(IDX_KIGYO_CD, xIdx))) Then
                Call asCreateHtml_MeisaiSearch_TableField_Kigyo(xIdx)
                xPreKigyoCd = aparrRecordTbl(IDX_KIGYO_CD, xIdx)
            End If
            If (apbolCheckGyotaiKyotsu = "true") And (cInt(xPreGyotaiCd) <> cInt(aparrRecordTbl(IDX_GYOTAI_CD, xIdx))) Then
                Call asCreateHtml_MeisaiSearch_TableField_Gyotai(xIdx)
                xPreGyotaiCd = aparrRecordTbl(IDX_GYOTAI_CD, xIdx)
            End If
            Call asCreateHtml_MeisaiSearch_TableField_Tenpo(xIdx)
        End If
        xPageIdx = xPageIdx + 1
    Next
End If
%>
</table>

<%'検索条件の保持用hidden（ページネーション時に使用するため）%>

<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<colgroup>
    <col width="70px"><%'設定：ﾊﾟﾀｰﾝ1%>
    <col width="70px"><%'設定：ﾊﾟﾀｰﾝ2%>
    <col width="100px"><%'店舗CD%>
    <col width="360px"><%'店舗名%>
    <col width="100px"><%'複写%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap colspan="2">設定</td>
    <td class="cell_header cell_center" nowrap rowspan="2">店舗CD</td>
    <td class="cell_header cell_center" nowrap rowspan="2">店舗名</td>
    <td class="cell_header cell_center" nowrap rowspan="2">複写</td>
</tr>
<tr>
    <td class="cell_header cell_center" nowrap>ﾊﾟﾀｰﾝ1</td>
    <td class="cell_header cell_center" nowrap>ﾊﾟﾀｰﾝ2</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Kigyo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Kigyo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（企業共通）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
 
%>
<tr>
    <td class="cell_alltenpo cell_center">
    <%'ﾊﾟﾀｰﾝ1%>
        <%If aparrRecordTbl(IDX_KIGYO_PATTERN1, vIdx) = "-1" Then%>
            &nbsp;
        <%Else%>
            済
        <%End If%>
    </td>
    <td class="cell_alltenpo cell_center">
    <%'ﾊﾟﾀｰﾝ2%>
        <%If aparrRecordTbl(IDX_KIGYO_PATTERN2, vIdx) = "-1" Then%>
            &nbsp;
        <%Else%>
            済
        <%End If%>
    </td>
    <td class="cell_alltenpo cell_left" colspan="2">
    <%'企業共通%>
        <span  class="forLinkText"  onclick="asOpenPopupUpdateLayer(0, '', 0, '', 0);">
            <% = cfHtmlEncode(aparrRecordTbl(IDX_KIGYO_NAME, vIdx)) %>
        </span>
    </td>
    <td class="cell_alltenpo cell_center" nowrap>
    <%'複写%>
        <%If aparrRecordTbl(IDX_KIGYO_COPY, vIdx) = "1" Then%>
            <img class="img_center img_button" name="imgBtnCopy" alt="複写" title="複写" src="<% = G_CON_IMG_BTN_COPY %>"
                 onclick="asOpenPopupCopyLayer(0, '', 0, '');"/>
        <%Else%>
            &nbsp;
        <%End If%>
        
    </td>

</tr>
<%
End Sub



Sub asCreateHtml_MeisaiSearch_TableField_Gyotai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（業態共通）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
 
    Call csOutputLogDebug("asCreateHtml_MeisaiSearch_TableField_Kigyo(descriptionLoad_meisai.asp)", "業態共通情報の出力" , apblnConst_DebugMode)
%>
<tr>
    <td class="cell_gyotai cell_center">
    <%'ﾊﾟﾀｰﾝ1%>
        <%If aparrRecordTbl(IDX_GYOTAI_PATTERN1, vIdx) = "-1" Then%>
            &nbsp;
        <%Else%>
            済
        <%End If%>
    </td>
    <td class="cell_gyotai cell_center">
    <%'ﾊﾟﾀｰﾝ2%>
        <%If aparrRecordTbl(IDX_GYOTAI_PATTERN2, vIdx) = "-1" Then%>
            &nbsp;
        <%Else%>
            済
        <%End If%>
    </td>
    <td class="cell_gyotai cell_left" colspan="2">
    <%'業態共通%>
        <span  class="forLinkText"  onclick="asOpenPopupUpdateLayer(<% =aparrRecordTbl(IDX_GYOTAI_CD, vIdx) %>, '<% cwStr(aparrRecordTbl(IDX_GYOTAI_NAME, vIdx)) %>', 0, '', 0);">
            <% = cfHtmlEncode(aparrRecordTbl(IDX_GYOTAI_NAME, vIdx)) & "共通" %>
        </span>
    </td>
    <td class="cell_gyotai cell_center" nowrap>
    <%'複写%>
        <%If aparrRecordTbl(IDX_GYOTAI_COPY, vIdx) = "1" Then%>
            <img class="img_center img_button" name="imgBtnCopy" alt="複写" title="複写" src="<% = G_CON_IMG_BTN_COPY %>"
                 onclick="asOpenPopupCopyLayer(<% =aparrRecordTbl(IDX_GYOTAI_CD, vIdx) %>, '<% cwStr(aparrRecordTbl(IDX_GYOTAI_NAME, vIdx)) %>', 0, '');"/>
        <%Else%>
            &nbsp;
        <%End If%>
    </td>

</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Tenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Tenpo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（店舗個別）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
 
    Call csOutputLogDebug("asCreateHtml_MeisaiSearch_TableField_Kigyo(descriptionLoad_meisai.asp)", "店舗個別情報の出力" , apblnConst_DebugMode)
%>
<tr>
    <td class="cell_field cell_center">
    <%'ﾊﾟﾀｰﾝ1%>
        <%If aparrRecordTbl(IDX_TENPO_PATTERN1, vIdx) = "-1" Then%>
            &nbsp;
        <%Else%>
            済
        <%End If%>
    </td>
    <td class="cell_field cell_center">
    <%'ﾊﾟﾀｰﾝ2%>
        <%If aparrRecordTbl(IDX_TENPO_PATTERN2, vIdx) = "-1" Then%>
            &nbsp;
        <%Else%>
            済
        <%End If%>
    </td>
    <td class="cell_field cell_right">
    <%'店舗CD%>
        <% =aparrRecordTbl(IDX_TENPO_CD, vIdx) %>
    </td>
    <td class="cell_field cell_left">
    <%'店舗名%>
        <span  class="forLinkText"  onclick="asOpenPopupUpdateLayer(0, '', <% =aparrRecordTbl(IDX_TENPO_CD, vIdx) %>, '<% cwStr(aparrRecordTbl(IDX_TENPO_NAME, vIdx)) %>', 0);">
            <% = cfHtmlEncode(aparrRecordTbl(IDX_TENPO_NAME, vIdx)) %>
        </span>
    </td>
    <td class="cell_field cell_center" nowrap>
    <%'複写%>
        <%If aparrRecordTbl(IDX_TENPO_COPY, vIdx) = "1" Then%>
            <img class="img_center img_button" name="imgBtnCopy" alt="複写" title="複写" src="<% = G_CON_IMG_BTN_COPY %>"
                 onclick="asOpenPopupCopyLayer(0, '', <% =aparrRecordTbl(IDX_TENPO_CD, vIdx) %>, '<% cwStr(aparrRecordTbl(IDX_TENPO_NAME, vIdx)) %>', 0 );"/>
        <%Else%>
            &nbsp;
        <%End If%>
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
