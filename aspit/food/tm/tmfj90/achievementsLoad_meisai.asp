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
'*  ファイル名  : achievementsLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    'SQL結果の順番をCONST値に設定：実績テーブル用
    Const IDX_KOUMOKU_NAME             = 0  '表示項目名
    Const IDX_OUTLINE                  = 1  '説明
    Const IDX_DISPLAY_NAME             = 2  '実績項目表示名称
    Const IDX_DISPLAY_POSITION         = 3  '表示位置
    Const IDX_CATEGORY_KUBUN           = 4  'カテゴリ区分
    Const IDX_KOUMOKU_ID               = 5  '項目ID
    Const IDX_KINOU_ID                 = 6  '機能ID（リンクのリストと紐付）

    'SQL結果の順番をCONST値に設定：カテゴリ用
    Const IDX_CAT_CATEGORY_KUBUN        = 0  'カテゴリID
    Const IDX_CAT_CATEGORY_NAME         = 1  'カテゴリ名称

    'SQL結果の順番をCONST値に設定：実績テーブル用
    Const IDX_LINE_CNT                  = 0  '表示列項目数

    'SQL結果の順番をCONST値に設定：実績テーブル用
    Const IDX_LINK                      = 0  'リンク
    Const IDX_LINK_ID                   = 1  'リンク(機能ID)
    
    '「M_営業日報_ｶﾃｺﾞﾘ」取得用
    Dim xCategoryCnt
    Dim xCategoryTable()
    Dim xCategoryResultCode

    '「1行の表示項目数」取得用
    Dim xColAtLineCnt
    Dim xColAtLineTable()
    Dim xColAtLineResultCode
    
    '「MNT_営業日報_実績項目_遷移」からのリンク情報取得用
    Dim xLinkCnt
    Dim xLinkTable()
    Dim xLinkResultCode
    
    '「売上ﾎﾟｰﾀﾙ」関連の取得用
    Dim xPortalCnt
    Dim xPortalTable()
    Dim xPortalResultCode
    
    '検索モード
    Dim xSearchMode
    
    Dim xSelectedCategory

    '検索に使う企業コード（自分の企業コードか、またはゼロ）
    Dim apintSetKigyoCode
    
    Dim xstrSelectCategoryKubun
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
    xSearchMode                 = apRequestDataMap.GetStr("intSearchMode")
    xSelectedCategory           = apRequestDataMap.GetInt("hidSelectCategory", 0)
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    if cInt(xSearchMode) = cInt(P_CON_SEARCHMODE_DEFAULT) Then
        xstrSelectCategoryKubun     = ""
    else
        xstrSelectCategoryKubun     = apRequestDataMap.GetStrNullToDefault("intSelectCategory", cInt(P_CON_ACHIEVEMENTS_USE_CATEGORY_1))
    end if
    Call csOutputLogDebug("MAIN(achievementsLoad_meisai.asp)", "検索モード：【" & xSearchMode & "】" , apblnConst_DebugMode)
    Call csOutputLogDebug("MAIN(achievementsLoad_meisai.asp)", "選択したカテゴリ：【" & xstrSelectCategoryKubun & "】" , apblnConst_DebugMode)

    apblnIsError                = false
    apintCurrentPage            = 0
    apstrSourceId               = ""
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
    Call csOutputLogDebug("Main(achievementsLoad_meisai.asp)", "処理確認結果コード：" & apintResultCode , apblnConst_DebugMode)


    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call csOutputLogDebug("Main(achievementsLoad_meisai.asp)", "データ取得終了、表示情報作成開始" , apblnConst_DebugMode)

    'カテゴリデータ取得結果の判定
    If xCategoryResultCode = P_CON_RESULT_CODE_CATEGORY_NONE Then
        Call csOutputLogDebug("Main(achievementsLoad_meisai.asp)", "カテゴリ登録なし" , apblnConst_DebugMode)
        apintResultCode = xCategoryResultCode
        Call asCreateHtml_MeisaiSearch_Error()
    ElseIf xCategoryResultCode = G_CON_RESULT_CODE_NG Then
        Call csOutputLogDebug("Main(achievementsLoad_meisai.asp)", "カテゴリ取得エラー" , apblnConst_DebugMode)
        apintResultCode = xCategoryResultCode
        Call asCreateHtml_MeisaiSearch_Error()
    Else
        'カテゴリが取れた場合、メイン処理
        If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
            Call csOutputLogDebug("Main(achievementsLoad_meisai.asp)", "データ取得成功時" , apblnConst_DebugMode)
            Call asCreateHtml_MeisaiSearch()
        Else
            Call csOutputLogDebug("Main(achievementsLoad_meisai.asp)", "データ取得エラー時" , apblnConst_DebugMode)
            Call asCreateHtml_MeisaiSearch_Error()
        End If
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
    
    '自データ有無のチェック
    If (afCheck_ExistMyData() = false) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    if (xSearchMode = P_CON_SEARCHMODE_CATEGORYCHANGE) Then
        If Not afGetWorkDataList_CategoryChange() Then
            Exit Sub
        End If
    
    Elseif (xSearchMode = P_CON_SEARCHMODE_PORTALBUTTON) Then
        If Not afGetWorkDataList_PortalButton() Then
            Exit Sub
        End If
    Else
        If Not afGetWorkDataList_Default() Then
            Exit Sub
        End If
    
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afCheck_ExistMyData()
'************************************************************************
'*  関数名      : Function afGetWorkData_Achievements
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xSqlDataCount

    Dim xSqlCount
    Dim xtblMyself()
    Dim xcntMyself

    afCheck_ExistMyData = false

    apintSetKigyoCode = Session("wk_ComCd")
    
    Set xParameterList = New ParameterList
    
    '先に、自分のマスタ（営業日報_実績項目設定）が存在するかチェック
    xSqlCount = ""
    xSqlCount = xSqlCount & " SELECT TOP 1 * FROM M_営業日報_実績項目設定 "
    xSqlCount = xSqlCount & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    Select Case cfMkArraySearchData_Param(xSqlCount, xParameterList, xcntMyself, xtblMyself, "afGetWorkDataList_Achievements(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '企業コードを共通のもの（0）に設定
        apintSetKigyoCode = P_CON_PUBLIC_COMPANY_CODE
        Call csOutputLogDebug("afGetWorkData_Achievements(achievementsLoad_meisai.asp)", "自データ登録なしのため、基本データ（企業コード＝０）を対象に設定", apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
    End Select

    Set xParameterList = Nothing
    
    afCheck_ExistMyData = True
    
End Function


Function afGetWorkDataList_Default()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Default
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afGetWorkDataList_Default = False
    
    '（１）カテゴリの取得
    If (afGetWorkData_Category() = false) Then
        Exit Function
    End If
    
    '（２）１行の表示項目数取得
    If (afGetWorkData_ColAtLine() = false) Then
        Exit Function
    End If
    
    '（３）実績項目設定情報取得
    If (afGetWorkData_Achievements() = false) Then
        Exit Function
    End If
    
    '（４）リンク先一覧
    If (afGetWorkData_Link() = false) Then
        Exit Function
    End If
    
    '（５）売上ポータル個別企業設定
    If (afGetWorkData_Portal() = false) Then
        Exit Function
    End If
    
    afGetWorkDataList_Default = True
    
End Function


Function afGetWorkDataList_CategoryChange()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_CategoryChange
'*  機能概要    : 明細表示用データを取得（カテゴリ変更時）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afGetWorkDataList_CategoryChange = False
    
    '（１）カテゴリの取得
    If (afGetWorkData_Category() = false) Then
        Exit Function
    End If
    
    '（２）１行の表示項目数取得
    If (afGetWorkData_ColAtLine() = false) Then
        Exit Function
    End If
    
    '（３）実績項目設定情報取得
    If (afGetWorkData_Achievements() = false) Then
        Exit Function
    End If
    
    '（４）リンク先一覧
    If (afGetWorkData_Link() = false) Then
        Exit Function
    End If
    
    '（５）売上ポータル個別企業設定
    If (afGetWorkData_Portal() = false) Then
        Exit Function
    End If
    
    afGetWorkDataList_CategoryChange = True
    
End Function

Function afGetWorkDataList_PortalButton()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_PortalButton
'*  機能概要    : 明細表示用データを取得（ポータルボタン押下時）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afGetWorkDataList_PortalButton = False
    
    '（１）カテゴリの取得
    If (afGetWorkData_Category() = false) Then
        Exit Function
    End If
    
    '（２）１行の表示項目数取得
    If (afGetWorkData_ColAtLine() = false) Then
        Exit Function
    End If
    
    '（３）実績項目設定情報取得
    If (afGetWorkData_Achievements_Portal() = false) Then
        Exit Function
    End If
    
    '（４）リンク先一覧
    If (afGetWorkData_Link() = false) Then
        Exit Function
    End If
    
    '（５）売上ポータル個別企業設定
    If (afGetWorkData_Portal() = false) Then
        Exit Function
    End If
    
    afGetWorkDataList_PortalButton = True
    
End Function
    

Function afGetWorkData_Category()
'************************************************************************
'*  関数名      : Function afGetWorkData_Category
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xSqlDataCount
    
    afGetWorkData_Category = false
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "   ISNULL([ｶﾃｺﾞﾘ区分], '') AS ｶﾃｺﾞﾘ区分"     '0
    xSql = xSql & " , [ｶﾃｺﾞﾘ名称]"     '1
    xSql = xSql & " FROM [M_営業日報_ｶﾃｺﾞﾘ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND   [表示制御ﾌﾗｸﾞ] = 1"        '表示制御ﾌﾗｸﾞ＝１：表示ON
    xSql = xSql & " AND   [ｶﾃｺﾞﾘ区分] IN (?, ?, ?)"  'カテゴリ区分 1～3
    xSql = xSql & " ORDER BY [表示順] ASC "
    xSql = xSql & "       ,  [ｶﾃｺﾞﾘ区分] ASC "
    
    'カテゴリ表示については、自企業のカテゴリ（企業０ではない）
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(P_CON_ACHIEVEMENTS_USE_CATEGORY_1, 1, 0) 'カテゴリ区分１, numeric(1, 0)
    Call xParameterList.AddNumeric(P_CON_ACHIEVEMENTS_USE_CATEGORY_2, 1, 0) 'カテゴリ区分２, numeric(1, 0)
    Call xParameterList.AddNumeric(P_CON_ACHIEVEMENTS_USE_CATEGORY_3, 1, 0) 'カテゴリ区分３, numeric(1, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCategoryCnt, xCategoryTable, "afGetWorkDataList_Category(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        xCategoryResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        'カテゴリのNOTFOUNDの場合は個別でエラーメッセージを出す必要があるため、ステータスはPG固有を使用
        Call csOutputLogDebug("afGetWorkData_Category(achievementsLoad_meisai.asp)", "カテゴリ登録なし" & xCategoryCnt , apblnConst_DebugMode)
        xCategoryResultCode = P_CON_RESULT_CODE_CATEGORY_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        xCategoryResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End Select
    
    Call csOutputLogDebug("afGetWorkData_Category(achievementsLoad_meisai.asp)", "取得カテゴリ数：" & xCategoryCnt , apblnConst_DebugMode)

    '選択対象のカテゴリを取得
    If (xstrSelectCategoryKubun = "") Then
        '未設定の場合は、１レコード目のカテゴリ区分を取得
        xstrSelectCategoryKubun = xCategoryTable(IDX_CAT_CATEGORY_KUBUN, 0)
    End If

    Set xParameterList = Nothing
    
    afGetWorkData_Category = true

End Function

Function afGetWorkData_ColAtLine()
'************************************************************************
'*  関数名      : Function afGetWorkData_ColAtLine
'*  機能概要    : １行の表示項目数取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xSqlDataCount
    
    afGetWorkData_ColAtLine = false
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   表示列項目数 "
    xSql = xSql & " FROM M_営業日報_実績項目設定_列項目数 WITH(NOLOCK)"
    xSql = xSql & " WHERE "
    xSql = xSql & "   企業CD = ? "
    Call xParameterList.AddNumeric(apintSetKigyoCode, 8, 0)               '企業コード, numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xColAtLineCnt, xColAtLineTable, "afGetWorkDataList_ColAtLine(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        xColAtLineResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        xColAtLineResultCode = G_CON_RESULT_CODE_NO_DATA
        'Erase xColAtLineTable
    Case Else
        'SQL_SUCCESS
    End Select
    
    if xColAtLineResultCode = G_CON_RESULT_CODE_NO_DATA then
        'NOTFOUNDの場合、企業コード＝０のものをとってくる
        xParameterList.Clear()
        Call xParameterList.AddNumeric(P_CON_PUBLIC_COMPANY_CODE, 8, 0)    '企業コード=0, numeric(8, 0)
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xColAtLineCnt, xColAtLineTable, "afGetWorkDataList_ColAtLine(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG, SQL_DATA_NONE
            xColAtLineResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_SUCCESS
            xColAtLineResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        End Select
    End if
    Call csOutputLogDebug("afGetWorkData_ColAtLine(achievementsLoad_meisai.asp)", "１行表示項目数：" & xColAtLineCnt , apblnConst_DebugMode)

    Set xParameterList = Nothing
    
    afGetWorkData_ColAtLine = true

End Function
    
Function afGetWorkData_Achievements()
'************************************************************************
'*  関数名      : Function afGetWorkData_Achievements
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xSqlDataCount

    Dim xSqlCount
    Dim xtblMyself()
    Dim xcntMyself

    afGetWorkData_Achievements = false

    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  TBL_可能.表示項目名"        '0
    xSql = xSql & ", TBL_可能.説明"              '1
    xSql = xSql & ", ISNULL(TBL_実績.実績項目表示名称, TBL_可能.表示項目名) AS 実績項目表示名称"  '2
    xSql = xSql & ", ISNULL(TBL_実績.表示位置, 0) AS 表示位置"          '3
    xSql = xSql & ", TBL_実績.ｶﾃｺﾞﾘ区分"         '4
    xSql = xSql & ", TBL_可能.項目ID"            '5
    xSql = xSql & ", ISNULL(TBL_実績.機能ID, '') AS 機能ID"        '6
    xSql = xSql & " FROM  MNT_営業日報_実績項目_出力可能項目 TBL_可能 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN M_営業日報_実績項目設定 TBL_実績 WITH(NOLOCK)"
    xSql = xSql & " ON  TBL_可能.項目ID = TBL_実績.項目ID"
    xSql = xSql & " AND TBL_実績.企業CD = ? "
    xSql = xSql & " AND TBL_実績.ｶﾃｺﾞﾘ区分 = ?"
    xSql = xSql & " ORDER BY TBL_可能.表示順 ASC"
    xSql = xSql & "        , TBL_可能.項目ID ASC"
    Call xParameterList.AddNumeric(apintSetKigyoCode, 8, 0)              '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(xstrSelectCategoryKubun, 1, 0)        'カテゴリ区分, numeric(1, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList_Achievements(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        'Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
        apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End Select
    
    aplngDataCount = aplngRecordCnt
    Call csOutputLogDebug("afGetWorkData_Achievements(achievementsLoad_meisai.asp)", "実績項目取得：" & aplngRecordCnt , apblnConst_DebugMode)

    Set xParameterList = Nothing
    
    afGetWorkData_Achievements = True
    
End Function


Function afGetWorkData_Achievements_Portal()
'************************************************************************
'*  関数名      : Function afGetWorkData_Achievements_Portal
'*  機能概要    : 明細表示用データを取得(ポータルボタン押下時用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xSqlDataCount

    afGetWorkData_Achievements_Portal = false

    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     TBL_実績可能.表示項目名 "
    xSql = xSql & "   , TBL_実績可能.説明 "
    xSql = xSql & "   , ISNULL(TBL_環境可能.表示項目名, TBL_実績可能.表示項目名) AS 表示名称 "
    xSql = xSql & "   , ISNULL(TBL_環境設定.表示順, 0) AS 表示順 "
    xSql = xsql & "   , '' AS ｶﾃｺﾞﾘ区分 "
    xSql = xsql & "   , TBL_実績可能.項目ID AS 項目ID "
    xSql = xSql & "   , ISNULL(TBL_環境設定.機能ID, '') AS 機能ID "
    xSql = xSql & " FROM MNT_営業日報_実績項目_出力可能項目 TBL_実績可能 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN MNT_営業日報_実績項目_ﾎﾟｰﾀﾙ関連付け TBL_実績関連 WITH(NOLOCK) "
    xSql = xSql & "   ON  TBL_実績可能.項目ID = TBL_実績関連.項目ID_営業日報 "
    xSql = xSql & "   LEFT JOIN M_環境設定_売上_日報設定 TBL_環境設定 WITH(NOLOCK) "
    xSql = xSql & "   ON  TBL_環境設定.項目ID = TBL_実績関連.項目ID_ﾎﾟｰﾀﾙ "
    xSql = xSql & "   AND TBL_環境設定.企業CD = ? "
    xSql = xSql & "   LEFT JOIN MNT_環境設定_出力可能項目 TBL_環境可能 WITH(NOLOCK) "
    xSql = xSql & "   ON  TBL_環境可能.項目ID = TBL_実績関連.項目ID_営業日報 "
    xSql = xSql & "   AND TBL_環境可能.ｼｽﾃﾑID = 1 "  'システムID=1:売上

    'ポータルの紐づき数、ポータルの実行結果ともに自分の企業コード
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkData_Achievements_Portal(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        'Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
        apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End Select
    
    aplngDataCount = aplngRecordCnt
    Call csOutputLogDebug("afGetWorkData_Achievements(achievementsLoad_meisai.asp)", "実績項目取得：" & aplngRecordCnt , apblnConst_DebugMode)

    Set xParameterList = Nothing
    
    afGetWorkData_Achievements_Portal = True
    
End Function

Function afGetWorkData_Link()
'************************************************************************
'*  関数名      : Function afGetWorkData_Link
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xSqlDataCount
    
    afGetWorkData_Link = false
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   遷移先名称 "  '0
    xSql = xSql & "  ,機能ID "      '1
    xSql = xSql & " FROM MNT_営業日報_実績項目_遷移 WITH(NOLOCK)"
    xSql = xSql & " WHERE "
    xSql = xSql & "   企業CD = ? "

    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xLinkCnt, xLinkTable, "afGetWorkDataList_Link(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        xLinkResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        xLinkResultCode = G_CON_RESULT_CODE_NO_DATA
        'Erase xColAtLineTable
    Case Else
        'SQL_SUCCESS
    End Select

    if xLinkResultCode = G_CON_RESULT_CODE_NO_DATA then
        'NOTFOUNDの場合、企業コード＝０のものをとってくる
        xParameterList.Clear()
        Call xParameterList.AddNumeric(P_CON_PUBLIC_COMPANY_CODE, 8, 0)    '企業コード=0, numeric(8, 0)
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xLinkCnt, xLinkTable, "afGetWorkDataList_Link(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG, SQL_DATA_NONE
            xLinkResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_SUCCESS
            xLinkResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        End Select
    End if
    
    Call csOutputLogDebug("afGetWorkData_Link(achievementsLoad_meisai.asp)", "リンク先数取得：" & xLinkCnt , apblnConst_DebugMode)

    Set xParameterList = Nothing
    
    afGetWorkData_Link = true

End Function


Function afGetWorkData_Portal()
'************************************************************************
'*  関数名      : Function afGetWorkData_Portal
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xSqlDataCount
    
    afGetWorkData_Portal = false
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   企業CD "
    xSql = xSql & "   , 項目ID "
    xSql = xSql & "   , 機能ID "
    xSql = xSql & " FROM M_環境設定_売上_日報設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE "
    xSql = xSql & "   企業CD = ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xPortalCnt, xPortalTable, "afGetWorkDataList_Portal(achievementsLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        xLinkResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS, SQL_DATA_NONE（NOTFOUNDでも処理を続ける）
    End Select

    Call csOutputLogDebug("afGetWorkData_Portal(achievementsLoad_meisai.asp)", "紐づきポータル数：" & xPortalCnt , apblnConst_DebugMode)
    
    Set xParameterList = Nothing
    
    afGetWorkData_Portal = true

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
    <div class="divAchievementsJyoken left" style="margin : 5px;">
        <table>
        <colgroup>
            <col width="80px">
            <col width="*">
            <col width="150px">
            <col width="80px">
            <col width="*">
            <col width="150px">
        </colgroup>
        </table>
    </div>
</div>
<div id="divResult_AchievementsMeisaiSearch">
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
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdxDisplay         '画面に表示するテーブルのレコード数
    
%>
    <div>
    <%'実績グループ見出しの表示 %>
<%
    asCreateHtml_CategorySelects()
%>
    </br>
    
    <div>

    <%'表示項目数%>
<%
    asCreateHtml_ColNumberAtLine()
%>

    <%'ポータルボタン%>
<%
    asCreateHtml_PortalButton()
%>
    </div>
    <%'列設定明細の表示 %>
    </br>
    <div>
<%
    asCreateHtml_AchievementsSearch()
%> 
    </div>
    </div>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub

Sub asCreateHtml_CategorySelects()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CategorySelects()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xIdxSelect          'SQLでとってきたレコード数に対するカウンタ
    Dim xStrCompareTarget   'オプションにチェックを付ける対象となる文字列（IDと比較）
    
%>
    <table class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="auto"><%'タイトル%>
            <col width="auto"><%'カテゴリのオプションボタン%>
        </colgroup>
        <tr>
            <td class="cell_header cell_center" nowrap><% cwStr(P_CON_ACHIEVEMENTS_TITLE_CATEGORY) %></td>
            <td class="cell_field cell_left" nowrap>

    <%
    'オプション部分の表示
    If aplngRecordCnt > 0 Then
        For xIdxSelect = 0 To xCategoryCnt - 1
    %>
            <input type="radio" value="<%cwStr(xCategoryTable(IDX_CAT_CATEGORY_KUBUN, xIdxSelect))%>" 
                                name="rdoSelectCategory" 
                                id="rdoSelectCategory_<% cwStr(xIdxSelect) %>"   
                                <% =cfCompareToChecked(xCategoryTable(IDX_CAT_CATEGORY_KUBUN, xIdxSelect),xstrSelectCategoryKubun)%>
                                onclick="asAchievementSearch_Category()" />
            <label for="rdoSelectCategory_<% cwStr(xIdxSelect) %>"><%cwStr(xCategoryTable(IDX_CAT_CATEGORY_NAME, xIdxSelect))%></label>
    <%
        Next
    End If
    %>
            <input type="hidden" name="hidSelectCategory" id="hidSelectCategory" value="<% cwStr(xstrSelectCategoryKubun) %>" />
            </td>
        </tr>
    </table>
<%
End Sub


Sub asCreateHtml_ColNumberAtLine()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ColNumberAtLine()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xIdx

%>
    １行の表示項目数：

    <select id="intAchievementsSelectAtLine" class="selNum2" onfocus="this.prevValue=this.value;" >
        <% For xIdx = 1 To CInt(P_CON_ACHIEVEMENTS_MAXCOL_AT_LINE) %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xColAtLineTable(IDX_LINE_CNT, 0), xIdx)) %>><% cwStr(xIdx) %></option>
        <% Next %>
    </select>

<%
End Sub

Sub asCreateHtml_PortalButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_PortalButton()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xIdx

%>
    <% 
    '売上ポータルにHITがある場合のみ、ボタン表示
    If (xPortalCnt > 0) Then 
    %>
        <input type="button" name="btnPortal" id="btnPortal" value="売上ポータル設定内容反映" onclick="asAchievementSearch_Portal()">
    <%
    End If
    %>

<%
End Sub

Sub asCreateHtml_AchievementsSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_AchievementsSearch()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xIdxSelect          'SQLでとってきたレコード数に対するカウンタ

%>
    <table class="tbl_radius tbl_shadow tbl_border">
<%
    'ヘッダ部分作成
    Call asCreateHtml_AchievementsSearch_TableHeader()
    
    'レコード部分作成
    If aplngRecordCnt > 0 Then
        For xIdxSelect = 0 To aplngRecordCnt - 1
            Call asCreateHtml_AchievementsSearch_TableField(xIdxSelect)
        Next
    End If
%>
    </table>
<%
End Sub

Sub asCreateHtml_AchievementsSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_AchievementsSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<colgroup>
    <col width="300px"><%'実績項目%>
    <col width="300px"><%'表示名称%>
    <col width="80px"><%'表示位置%>
    <col width="200px"><%'リンク先%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_ACHIEVEMENTS_TITLE_ITEM) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_ACHIEVEMENTS_TITLE_DISPLAY_NAME) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_ACHIEVEMENTS_TITLE_POTISION) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_ACHIEVEMENTS_TITLE_LINK) %></td>
</tr>
<%
End Sub


Sub asCreateHtml_AchievementsSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_AchievementsSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Dim xStrOrder
    Dim xStrOutline
    Dim xIdx
    xStrOrder = ""
    xStrOutline = ""
%>
<tr>
    <td class="cell_field cell_left" nowrap>
        <%
        If (aparrRecordTbl(IDX_OUTLINE, vIdx) = "") Then
            cwStr(aparrRecordTbl(IDX_KOUMOKU_NAME, vIdx))
        Else
            '改行コードの変換（ユーザーの入力ではない項目なので「<br>」の直接入力には対応しない）
            xStrOutline = aparrRecordTbl(IDX_OUTLINE, vIdx)
            xStrOutline = Replace(xStrOutline, vbCrLf, "<br>")
            xStrOutline = Replace(xStrOutline, vbCr, "<br>")
            xStrOutline = Replace(xStrOutline, vbLf, "<br>")
        %>
            <span class="forLinkText spanDescriptionLink" onclick="asjDisplayOutline(&quot;<%cwStr(aparrRecordTbl(IDX_KOUMOKU_NAME, vIdx))%>&quot;, &quot;<%cwStr(xStrOutline)%>&quot;)">
                <% cwStr(aparrRecordTbl(IDX_KOUMOKU_NAME, vIdx)) %>
            </span>
        <%
        End If
        %>
        <input type="hidden" id="strOutline_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_KOUMOKU_NAME, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="strAchievementsName_<% cwStr(vIdx) %>" style="width: 295px;" maxlength="30"
         value="<% cwStr(aparrRecordTbl(IDX_DISPLAY_NAME, vIdx)) %>" onchange="asChangedYet();" />
    </td>
    
    <%'表示位置%>
    <td class="cell_field cell_center" nowrap>
        <select id="intAchievementsPosition_<% cwStr(vIdx) %>" class="selNum3" onfocus="this.prevValue=this.value;" onchange="asChangedYet();" >
            <option value="" ></option>
            <% For xIdx = 1 To CInt(P_CON_ACHIEVEMENTS_POSITION_MAX) %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl(IDX_DISPLAY_POSITION, vIdx), xIdx)) %>><% cwStr(xIdx) %></option>
            <% Next %>
        </select>
    </td>

    <%'リンク先%>
    <td class="cell_field cell_center" nowrap>
        <select id="intAchievementsLink_<% cwStr(vIdx) %>"" class="sel_100per" onfocus="this.prevValue=this.value;" onchange="asChangedYet();" >
            <option value="" %></option>
            <% For xIdx = 1 To CInt(xLinkCnt) %>
                <option value="<% cwStr(xLinkTable(IDX_LINK_ID, xIdx - 1)) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl(IDX_KINOU_ID, vIdx), xLinkTable(IDX_LINK_ID, xIdx - 1))) %>><% cwStr(xLinkTable(IDX_LINK, xIdx - 1)) %></option>
            <% Next %>
        </select>
    </td>

    <%'hidden項目（キー用：カテゴリ区分、項目ID）%>
    <input type="hidden" id="strCategoryKubun_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_CATEGORY_KUBUN, vIdx)) %>" />
    <input type="hidden" id="strKoumokuID_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_KOUMOKU_ID, vIdx)) %>" />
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

