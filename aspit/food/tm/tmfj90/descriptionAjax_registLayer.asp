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
'*  ファイル名  : descriptionAjax_registLayer.asp
'*  機能概要    : 新規登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
    
    Const IDX_INITIAL_DATAKUBUN   = 0
    Const IDX_INITIAL_KIGYO_CD    = 1
    Const IDX_INITIAL_GYOTAI_CD   = 2
    Const IDX_INITIAL_GYOTAI_NAME = 3
    Const IDX_INITIAL_TENPO_CD    = 4
    Const IDX_INITIAL_TENPO_NAME  = 5
    
    Const IDX_GET_PATTERN_CD      = 0
    Const IDX_GET_USE_START_DAY   = 1
    Const IDX_GET_KOUMOKU_ID      = 2
    Const IDX_GET_FLEE_FLG        = 3
    Const IDX_GET_MENUGROUP_CD    = 4
    Const IDX_GET_MENUBUMON_CD    = 5
    Const IDX_GET_MENU_CD         = 6
    Const IDX_GET_MENU_NAME       = 7
    Const IDX_GET_DIRECT          = 8
    Const IDX_GET_UNIT            = 9
    Const IDX_GET_ORDERBY         = 10
    Const IDX_GET_DISP_FROM_DAY   = 11
    Const IDX_GET_DISP_TO_DAY     = 12

    '配列定義用（IDX_GET_****の最大値を設定してください）
    Const IDX_MAX_VALUE           = 12

    Const IDX_MENU_CD   = 0
    Const IDX_MENU_NAME = 1
    Const IDX_MENU_COUNT = 2

    Const IDX_MENUGROUP_CD    = 0
    Const IDX_MENUGROUP_NAME  = 1
    Const IDX_MENUGROUP_COUNT = 2
    
    Const IDX_MENUBUMON_CD    = 0
    Const IDX_MENUBUMON_NAME  = 1
    Const IDX_MENUBUMON_COUNT = 2
    
    'Ajax内共通変数定義
    Dim xTblInitial()
    Dim xCntInitial
    Dim xTblSelected()
    Dim xCntSelected
    Dim xTblGyotaiSelect()
    Dim xCntGyotaiSelect
    Dim xTblTenpoSelect()
    Dim xCntTenpoSelect
    Dim xTblMenuGroup()
    Dim xCntMenuGroup
    Dim xTblMenuBumon()
    Dim xCntMenuBumon
    
    '検索画面からの検索モードと、複写・更新時の選択業態、店舗（未該当時はゼロ設定）
    Dim xRegistMode
    Dim xChangePattern

    Dim apintSelectSetupUnit
    
    Dim xintMode            'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xstrLogonUserId     'ログオンユーザID
    Dim xintTenpoKubun      '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay        '基点日
    Dim xlngSelKigyoCd      '選択企業CD

    '業態、店舗SELECTおよび企業業態店舗のOptionのdisable
    Dim xstrDisableGyotaiSelect
    Dim xstrDisableTenpoSelect
    Dim xstrDisableKigyoOption
    Dim xstrDisableGyotaiOption
    Dim xstrDisableTenpoOption
    
    'パターンのオプション制御用
    Dim xstrPattern1Disabled
    Dim xstrPattern2Disabled
    Dim xstrPattern1Checked
    Dim xstrPattern2Checked
    Dim xintSelectedPattern
    
    Dim apintExistTenpoMenu
    Dim apCntMenus
    Dim aptblMenus() 
    
    Dim xintSearchChangedYet

    Dim apstrTargetDay

    Set apRequestDataMap = New RequestDataMap

    xRegistMode                 = apRequestDataMap.GetInt("hidRegistMode", 1)

    Call csOutputLogDebug("MAIN(descriptionAjax_registLayer.asp)", "xRegistMode  ：【" & xRegistMode & "】" , apblnConst_DebugMode)

    apSelectedGyotai            = apRequestDataMap.GetInt("hidSelectedGyotai", 0)
    apSelectedGyotaiName        = apRequestDataMap.GetStr("hidSelectedGyotaiName")
    apSelectedTenpo             = apRequestDataMap.GetInt("hidSelectedTenpo", 0)
    apSelectedTenpoName         = apRequestDataMap.GetStr("hidSelectedTenpoName")
    xChangePattern              = apRequestDataMap.GetInt("hidFromChangePatternAtCopyAndUpdate", 0)

    apdateUpdateDateFrom        = apRequestDataMap.GetStrNullToDefault("dateUpdateDateFrom", "")
    
    xintMode                    = apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
    xlngLogonKigyoCd            = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCd", 0)
    xstrLogonUserId             = apRequestDataMap.GetStr("idSelect_Common_LogonUserId")
    xintTenpoKubun              = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun", 9)
    xstrKitenDay                = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    xlngSelKigyoCd              = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCode", 0)
    
    xintSearchChangedYet       = apRequestDataMap.GetInt("hidSearchChangedYet", 0)
    
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())

    apstrTargetDay              = apRequestDataMap.GetStrNullToDefault("dateUpdateDateFrom", "")

    if isDate(apstrTargetDay) Then
        apstrTargetDay = apstrTargetDay
    else
        apstrTargetDay = Mid(apstrWorkCreateDate, 1, 10)
    end if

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
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL



    '空きのパターンがあるか
    Select Case xRegistMode
    Case P_CON_REGIST_MODE_NEW, P_CON_REGIST_MODE_CPY
        If xCntInitial = 0 Then
        Else
            apintSelectSetupUnit = xTblInitial(IDX_INITIAL_DATAKUBUN, 0)
        End If
    Case P_CON_REGIST_MODE_UPD
        '更新の場合は空きがなくてもいい
        if apSelectedGyotai = "0" And apSelectedTenpo = "0" then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_KIGYO
        elseif apSelectedGyotai <> "0" Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_GYOTAI
        elseif apSelectedTenpo <>  "0" Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_TENPO
        End if
    End Select
    
    '再描画の場合は、apintSelectSetupUnitを再設定
    If (cInt(xintSearchChangedYet) <> 0) Then
        If apSelectedGyotai <> 0 Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_GYOTAI
        ElseIf apSelectedTenpo <> 0 Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_TENPO
        Else
            apintSelectSetupUnit = P_CON_DATA_KUBUN_KIGYO
        End If
    End If

    Call csOutputLogDebug("MAIN(descriptionAjax_registLayer.asp)", "apstrLogName  ：【" & apstrLogName & "】" , apblnConst_DebugMode)
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_registLayer()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    
    
    If apintResultCode = G_CON_RESULT_CODE_NG Then
        Response.End
    End If
    

    '新規登録対象が無い場合は、終わり
    If ((xRegistMode = P_CON_REGIST_MODE_NEW Or xRegistMode = P_CON_REGIST_MODE_CPY) And xCntInitial = 0) Then
        apintResultCode = P_CON_RESULT_CODE_NO_ALL_REGISTERED
        Call asCreateHtml_ResultMessage_Layer(P_CON_INFO_MESSAGE_REGISTERED)
    Else
        If (xRegistMode = P_CON_REGIST_MODE_UPD) Then
            '更新時はラベル表示のみの特殊表示
            Call asCreateHtml_DescriptionSelects_ForUPD()
        Else
            Call asCreateHtml_DescriptionSelects()
        End If
        Call asCreateHtml_DescriptionDays()
        Call asCreateHtml_DescriptionCreateData()
    End If

    Call asCreateHtml_DescriptionCreateData_Hidden()

    Call csOutputLogDebug("MAIN(descriptionAjax_registLayer.asp)", "【終了】" , apblnConst_DebugMode)

    Set apRequestDataMap = Nothing
    
Sub asMain_registLayer()
'************************************************************************
'*  関数名      : Sub asMain_registLayer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    '--------------------------------------------------------
    ' データ取得処理が何かあれば
    '--------------------------------------------------------
    'とりあえずエラー判定入れておく
    If apRequestDataMap.GetBool("blnIsError") Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    '基本情報（空きの検索）は無条件で実施
    If Not asGetInitialInformationsBase() Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    '●画面表示情報（xTblSelected）は、条件により作成方法がちがう
    '（１）新規の場合は、SELECTの変更時のみデータ取得
    If (xRegistMode = P_CON_REGIST_MODE_NEW) Then
        If xintSearchChangedYet <> 0 Then
            If Not asGetInitialDisplayInformationsFromPost() Then
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit Sub
            End If
        End If
    End If
    '（２）更新の場合は、「xintSearchChangedYet（hidSearchChangedYet）」の変更での表示はないため、DBのみ
    If (xRegistMode = P_CON_REGIST_MODE_UPD) Then
        If Not asGetInitialDisplayInformationsFromDB() Then
            apintResultCode = G_CON_RESULT_CODE_NG
            Exit Sub
        End If
    End If
    '（３）複写の場合、DB（初期）とPOST（再表示）で使い分け
    If (xRegistMode = P_CON_REGIST_MODE_CPY) Then
        If xintSearchChangedYet <> 0 Then
            If Not asGetInitialDisplayInformationsFromPost() Then
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit Sub
            End If
        Else
            If Not asGetInitialDisplayInformationsFromDB() Then
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit Sub
            End If
        End If
    End If
    
    '空き情報取得
    Call asSetInitialInformations()
    
    If Not afGetGyotaiInfo() Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If Not afGetTenpoInfo() Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    'ﾒﾆｭｰ名設定
    If Not asSetMenuNameAll() Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If Not afGetMenuGroupInfo() Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If Not afGetMenuBumonInfo() Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If Not afGetOptionInformation() Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
End Sub
%>

<%
Function asGetInitialInformationsBase()
'************************************************************************
'*  関数名      : Sub asGetInitialInformationsBase()
'*  機能概要    : レイヤ表示時の初期データ取得（新規用）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xSql
    Dim xSqlKigyo
    Dim xSqlGyotai
    Dim xSqlTenpo
    Dim xParameterList
%>

<%  
    '企業、業態、店舗それぞれの情報を取得  
    asGetInitialInformationsBase = false
    
    Set xParameterList = New ParameterList

    '企業の情報取得
    xSqlKigyo = xSqlKigyo & " SELECT "
    xSqlKigyo = xSqlKigyo & "     1 AS ﾃﾞｰﾀ区分 "
    xSqlKigyo = xSqlKigyo & "   , 企業元ﾃｰﾌﾞﾙ.企業CD "
    xSqlKigyo = xSqlKigyo & "   , 0 AS 業態CD "
    xSqlKigyo = xSqlKigyo & "   , '' AS 業態名称 "
    xSqlKigyo = xSqlKigyo & "   , 0 AS 店舗CD "
    xSqlKigyo = xSqlKigyo & "   , '' AS 店舗名称 "
    xSqlKigyo = xSqlKigyo & " FROM (SELECT ? AS 企業CD) AS 企業元ﾃｰﾌﾞﾙ "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSqlKigyo = xSqlKigyo & " WHERE "
    xSqlKigyo = xSqlKigyo & "   NOT EXISTS( "
    xSqlKigyo = xSqlKigyo & "     SELECT * "
    xSqlKigyo = xSqlKigyo & "     FROM   M_営業日報_明細設定 WITH(NOLOCK) "
    xSqlKigyo = xSqlKigyo & "     WHERE  企業CD = ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSqlKigyo = xSqlKigyo & "     AND    業態CD = 0 "
    xSqlKigyo = xSqlKigyo & "     AND    店舗CD = 0 "
    xSqlKigyo = xSqlKigyo & "     ) "
    
    '業態の情報取得
    xSqlGyotai = xSqlGyotai & " SELECT "
    xSqlGyotai = xSqlGyotai & "     2 AS ﾃﾞｰﾀ区分 "
    xSqlGyotai = xSqlGyotai & "   , 企業CD "
    xSqlGyotai = xSqlGyotai & "   , 業態CD "
    xSqlGyotai = xSqlGyotai & "   , M_業態.業態名称 "
    xSqlGyotai = xSqlGyotai & "   , 0 AS 店舗CD "
    xSqlGyotai = xSqlGyotai & "   , '' AS 店舗名称  "
    xSqlGyotai = xSqlGyotai & " FROM M_業態 WITH(NOLOCK) "
    xSqlGyotai = xSqlGyotai & " WHERE "
    xSqlGyotai = xSqlGyotai & "   企業CD = ?  "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSqlGyotai = xSqlGyotai & "   AND NOT EXISTS (  "
    xSqlGyotai = xSqlGyotai & "     SELECT "
    xSqlGyotai = xSqlGyotai & "       *  "
    xSqlGyotai = xSqlGyotai & "     FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSqlGyotai = xSqlGyotai & "     WHERE "
    xSqlGyotai = xSqlGyotai & "       [M_営業日報_明細設定].[企業CD] = [M_業態].[企業CD]  "
    xSqlGyotai = xSqlGyotai & "       AND [M_営業日報_明細設定].[業態CD] = [M_業態].[業態CD]  "
    xSqlGyotai = xSqlGyotai & "       AND 店舗CD = 0 "
    xSqlGyotai = xSqlGyotai & "   )  "
    xSqlGyotai = xSqlGyotai & "   AND EXISTS (  "
    xSqlGyotai = xSqlGyotai & "     SELECT "
    xSqlGyotai = xSqlGyotai & "       *  "
    xSqlGyotai = xSqlGyotai & "     FROM [M_店舗]  WITH(NOLOCK) "
    xSqlGyotai = xSqlGyotai & "     WHERE "
    xSqlGyotai = xSqlGyotai & "       [M_店舗].[企業CD] = [M_業態].[企業CD]  "
    xSqlGyotai = xSqlGyotai & "       AND [M_店舗].[業態CD] = [M_業態].[業態CD]  "
    xSqlGyotai = xSqlGyotai & "       AND EXISTS ( "
    xSqlGyotai = xSqlGyotai & "         SELECT * FROM(  "
    xSqlGyotai = xSqlGyotai & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
    xSqlGyotai = xSqlGyotai & "         ) AS WK_店舗  "
    xSqlGyotai = xSqlGyotai & "       WHERE  WK_店舗.企業CD = [M_店舗].[企業CD]  "
    xSqlGyotai = xSqlGyotai & "         AND WK_店舗.店舗CD = [M_店舗].[店舗CD] "
    xSqlGyotai = xSqlGyotai & "     ) "
    xSqlGyotai = xSqlGyotai & "   ) "

    '店舗の情報取得
    xSqlTenpo = xSqlTenpo & " SELECT "
    xSqlTenpo = xSqlTenpo & "     3 AS ﾃﾞｰﾀ区分 "
    xSqlTenpo = xSqlTenpo & "   , M_店舗.企業CD "
    xSqlTenpo = xSqlTenpo & "   , M_店舗.業態CD "
    xSqlTenpo = xSqlTenpo & "   , '' AS 業態名称 "
    xSqlTenpo = xSqlTenpo & "   , M_店舗.店舗CD "
    xSqlTenpo = xSqlTenpo & "   , M_店舗.店舗名称  "
    xSqlTenpo = xSqlTenpo & " FROM ("
    xSqlTenpo = xSqlTenpo & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
    xSqlTenpo = xSqlTenpo & " ) WK_店舗 "
    xSqlTenpo = xSqlTenpo & " LEFT JOIN M_店舗 WITH(NOLOCK) " 
    xSqlTenpo = xSqlTenpo & "   ON  WK_店舗.企業CD = M_店舗.企業CD "
    xSqlTenpo = xSqlTenpo & "   AND WK_店舗.店舗CD = M_店舗.店舗CD "
    xSqlTenpo = xSqlTenpo & " WHERE "
    xSqlTenpo = xSqlTenpo & "   WK_店舗.企業CD = ?  "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSqlTenpo = xSqlTenpo & "   AND NOT EXISTS (  "
    xSqlTenpo = xSqlTenpo & "     SELECT "
    xSqlTenpo = xSqlTenpo & "       *  "
    xSqlTenpo = xSqlTenpo & "     FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSqlTenpo = xSqlTenpo & "     WHERE "
    xSqlTenpo = xSqlTenpo & "       [M_営業日報_明細設定].[企業CD] = [M_店舗].[企業CD]  "
    xSqlTenpo = xSqlTenpo & "       AND M_営業日報_明細設定.店舗CD = M_店舗.店舗CD "
    xSqlTenpo = xSqlTenpo & "   )  "

    Call csOutputLogDebug("MAIN(descriptionAjax_registLayer.asp)", "xSqlKigyo       ：【" & xSqlKigyo & "】" , apblnConst_DebugMode)
    Call csOutputLogDebug("MAIN(descriptionAjax_registLayer.asp)", "xSqlGyotai      ：【" & xSqlGyotai & "】" , apblnConst_DebugMode)
    Call csOutputLogDebug("MAIN(descriptionAjax_registLayer.asp)", "xSqlTenpo       ：【" & xSqlTenpo & "】" , apblnConst_DebugMode)

    '３本のSQLをUNIONでつなげる
    xSql = xSqlKigyo & " UNION ALL " & xSqlGyotai & " UNION ALL " & xSqlTenpo
    
    'サブクエリとして取得し、ORDERBYでならべる
    xSql = "SELECT * FROM (" & xSql & ") TBL1 ORDER BY ﾃﾞｰﾀ区分, 企業CD ASC, 業態CD ASC, 店舗CD ASC"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCntInitial, xTblInitial, "asGetInitialInformationsBase(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTblInitial
    Case Else
        'SQL_SUCCESS
    End Select

    Set xParameterList = Nothing
    
    asGetInitialInformationsBase = true
%>
<%
End Function
%>

<%
Function asGetInitialDisplayInformationsFromDB()
'************************************************************************
'*  関数名      : Sub asGetInitialDisplayInformationsFromDB()
'*  機能概要    : レイヤ表示時の初期データ取得（更新、複写の「選択対象」取得）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xSql
    Dim xSqlAddCondition
    Dim xParameterList
    
    Dim xstrDayYMD
    
%>
<%
    '企業、業態、店舗それぞれの情報を取得
    asGetInitialDisplayInformationsFromDB = false

    
    Set xParameterList = New ParameterList

    '取得対象
    '※メニュー名は、POSTからのデータ取得もあるためここではとらない
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     ﾊﾟﾀｰﾝCD "
    xSql = xSql & "     , ﾊﾟﾀｰﾝ使用開始日 "
    xSql = xSql & "     , 明細項目ID "
    xSql = xSql & "     , 自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "     , ﾒﾆｭｰ部門CD "
    xSql = xSql & "     , ﾒﾆｭｰCD "
    xSql = xSql & "     , '' AS ﾒﾆｭｰ名 "
    xSql = xSql & "     , 明細項目名称 "
    xSql = xSql & "     , 単位名称 "
    xSql = xSql & "     , 表示順 "
    xSql = xSql & "     , 表示期間開始日 "
    xSql = xSql & "     , 表示期間終了日 "
    xSql = xSql & " FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    xSql = xSql & "     AND 業態CD = ? "
    xSql = xSql & "     AND 店舗CD = ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectedGyotai, 4, 0)       '業態コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apSelectedTenpo , 4, 0)       '店舗コード, numeric(4, 0)

    xSqlAddCondition = ""
    If xChangePattern = 0 Then
        'コピー、または複写のとき
        xSqlAddCondition = xSqlAddCondition & "     AND ﾊﾟﾀｰﾝ使用開始日 <= ? "
        xSqlAddCondition = xSqlAddCondition & "     AND ﾊﾟﾀｰﾝ使用終了日 >= ? "
        xstrDayYMD = Mid(apstrWorkCreateDate, 1, 10)
        Call xParameterList.AddVarchar(xstrDayYMD, 10)     '作成日時, varchar(10)
        Call xParameterList.AddVarchar(xstrDayYMD, 10)     '作成日時, varchar(10)
    Else
        '新規、またはパターン切替時
        xSqlAddCondition = xSqlAddCondition & "     AND ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xChangePattern, 1, 0)     'パターンコード, numeric(1,0)
    End If
    
    Select Case cfMkArraySearchData_Param(xSql & xSqlAddCondition, xParameterList, xCntSelected, xTblSelected, "asGetInitialDisplayInformationsFromDB(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTblSelected
        xParameterList.Clear()
        
        if xChangePattern = 0 Then
            'NOTFOUNDの場合、「日付が範囲に入っていない場合（未来のみの場合）」がありうる
            Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業コード, numeric(8, 0)
            Call xParameterList.AddNumeric(apSelectedGyotai, 4, 0)       '業態コード, numeric(4, 0)
            Call xParameterList.AddNumeric(apSelectedTenpo , 4, 0)       '店舗コード, numeric(4, 0)
            xSqlAddCondition = ""
            xSqlAddCondition = xSqlAddCondition & " AND ﾊﾟﾀｰﾝ使用開始日 = ("
            xSqlAddCondition = xSqlAddCondition & " SELECT TOP 1 ﾊﾟﾀｰﾝ使用開始日 "
            xSqlAddCondition = xSqlAddCondition & " FROM M_営業日報_明細設定 WITH (NOLOCK) "
            xSqlAddCondition = xSqlAddCondition & " WHERE "
            xSqlAddCondition = xSqlAddCondition & "     企業CD = ? "
            xSqlAddCondition = xSqlAddCondition & "     AND 業態CD = ? "
            xSqlAddCondition = xSqlAddCondition & "     AND 店舗CD = ? "
            xSqlAddCondition = xSqlAddCondition & " ORDER BY ﾊﾟﾀｰﾝ使用開始日 ASC) "
            Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業コード, numeric(8, 0)
            Call xParameterList.AddNumeric(apSelectedGyotai, 4, 0)       '業態コード, numeric(4, 0)
            Call xParameterList.AddNumeric(apSelectedTenpo , 4, 0)       '店舗コード, numeric(4, 0)
            Select Case cfMkArraySearchData_Param(xSql & xSqlAddCondition, xParameterList, xCntSelected, xTblSelected, "asGetInitialDisplayInformationsFromDB(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG
                apintResultCode = G_CON_RESULT_CODE_NG
                Set xParameterList = Nothing
                Exit Function
            Case SQL_DATA_NONE
                Erase xTblSelected
    
            Case Else
                'SQL_SUCCESS
            End Select
        End if

    Case Else
        'SQL_SUCCESS
    End Select


    Set xParameterList = Nothing
    
    asGetInitialDisplayInformationsFromDB = true
%>
<%
End Function
%>

<%
Function asGetInitialDisplayInformationsFromPost()
'************************************************************************
'*  関数名      : Sub asGetInitialDisplayInformationsFromPost()
'*  機能概要    : レイヤ表示時の初期データ取得（再表示での画面情報からの描画用）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xIdx
    Dim xintBunrui
    
%>
<%   
    asGetInitialDisplayInformationsFromPost = false
    
    Redim xTblSelected(IDX_MAX_VALUE + 1, P_CON_MAX_AT_PATTERN)
    xCntSelected = P_CON_MAX_AT_PATTERN 
    For xIdx = 0 To xCntSelected  - 1
        xTblSelected(IDX_GET_USE_START_DAY, xIdx) = apdateUpdateDateFrom
        xintBunrui = apRequestDataMap.GetInt("idSelectBunrui_" & xIdx, 0)
        
        '分類の判定による、グループ、部門、メニュー、直接入力の設定（不要分には設定しない）
        Select Case xintBunrui
        Case cInt(aparrSelectBunruiID(0))
            xTblSelected(IDX_GET_MENUGROUP_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENUBUMON_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENU_CD, xIdx) = ""
            xTblSelected(IDX_GET_DIRECT, xIdx) = ""
        Case cInt(aparrSelectBunruiID(1))
            xTblSelected(IDX_GET_MENUGROUP_CD, xIdx) = apRequestDataMap.GetInt("idSelectMenuGroup_" & xIdx, 0)
            xTblSelected(IDX_GET_MENUBUMON_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENU_CD, xIdx) = ""
            xTblSelected(IDX_GET_DIRECT, xIdx) = ""
        Case cInt(aparrSelectBunruiID(2))
            xTblSelected(IDX_GET_MENUGROUP_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENUBUMON_CD, xIdx) = apRequestDataMap.GetInt("idSelectMenuBumon_" & xIdx, 0)
            xTblSelected(IDX_GET_MENU_CD, xIdx) = ""
            xTblSelected(IDX_GET_DIRECT, xIdx) = ""
        Case cInt(aparrSelectBunruiID(3))
            xTblSelected(IDX_GET_MENUGROUP_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENUBUMON_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENU_CD, xIdx) = apRequestDataMap.GetStr("idTextMenuCode_" & xIdx)
            xTblSelected(IDX_GET_DIRECT, xIdx) = ""
        Case cInt(aparrSelectBunruiID(4))
            xTblSelected(IDX_GET_MENUGROUP_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENUBUMON_CD, xIdx) = 0
            xTblSelected(IDX_GET_MENU_CD, xIdx) = ""
            xTblSelected(IDX_GET_DIRECT, xIdx) = apRequestDataMap.GetStr("idTextDirect_" & xIdx)
        End Select

        'その他の設定値（単位、順序、表示開始日FROM-TO）
        xTblSelected(IDX_GET_UNIT, xIdx) = apRequestDataMap.GetStrNullToDefault("idTextUnit_" & xIdx, "")
        xTblSelected(IDX_GET_ORDERBY, xIdx) = apRequestDataMap.GetStrNullToDefault("idTextOrderby_" & xIdx, "")
        xTblSelected(IDX_GET_DISP_FROM_DAY, xIdx) = apRequestDataMap.GetStrNullToDefault("idDisplayFrom_" & xIdx, "")
        xTblSelected(IDX_GET_DISP_TO_DAY, xIdx) = apRequestDataMap.GetStrNullToDefault("idDisplayTo_" & xIdx, "")
        
        xTblSelected(IDX_GET_PATTERN_CD, xIdx) = apintSelectSetupUnit
        xTblSelected(IDX_GET_KOUMOKU_ID, xIdx) = xIdx + 1

    Next
    
    asGetInitialDisplayInformationsFromPost = true
%>
<%
End Function
%>


<%
Function asSetMenuNameAll()
'************************************************************************
'*  関数名      : Sub asSetMenuNameAll()
'*  機能概要    : ﾒﾆｭｰ名の取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    asSetMenuNameAll = false

    Dim xIdx
    
    Dim xMenuCode
    Dim xMenuName
    
    Dim xstrStartDay
    
    xstrStartDay = xstrKitenDay
    If xCntSelected > 0 Then
        If (isDate(xTblSelected(IDX_GET_USE_START_DAY, 0))) Then
            xstrStartDay = xTblSelected(IDX_GET_USE_START_DAY, 0)
        End If
    End If

    '--------------------------------------------------------
    ' データ取得
    '--------------------------------------------------------
    If Not afCheckExistTenpoMenu() Then
        Exit Function
    End If
    
    For xIdx = 0 To xCntSelected  - 1
        xMenuCode = xTblSelected(IDX_GET_MENU_CD, xIdx)
        If xMenuCode <> "" Then
            If (apintExistTenpoMenu = 0) Then
                If Not afGetMenuList(xMenuCode) Then
                    Exit Function
                End If
            Else
                If Not afGetMenuList_TenpoOnly(xMenuCode) Then
                    Exit Function
                End If
            End If
                    
            xMenuName = ""
            
            If apCntMenus = 1 Then
                xMenuName = aptblMenus(IDX_MENU_NAME, 0)
                'メニュー名使用の新旧判断基準はあくまで「使用開始日」
                If (apTblMenus(IDX_MENU_COUNT, 0) > 1) Then
                    xMenuName = xMenuName & "　他"
                End If
            End If

            xtblSelected(IDX_GET_MENU_NAME, xIdx) = xMenuName
        End If
    Next

    asSetMenuNameAll = true
%>
<%
End Function
%>


<%
Function afCheckExistTenpoMenu()
'************************************************************************
'*  関数名      : Function afCheckExistTenpoMenu()
'*  機能概要    : 店舗メニューの存在チェック
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%    
    Dim xSql
    Dim xParameterList
    Dim xtblWork()
    
    afCheckExistTenpoMenu  = false

    '店舗指定じゃない場合は、チェック不要
    
    if apSelectedTenpo = "0" Then
        apintExistTenpoMenu = 0
        afCheckExistTenpoMenu = True
        Exit Function
    End if
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT Top 1 ﾒﾆｭｰCD, ﾒﾆｭｰ名称 "
    xSql = xSql & " FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD =  ? "
    xSql = xSql & " AND 店舗CD =  ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectedTenpo, 4, 0)                   '店舗コード, numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintExistTenpoMenu, xtblWork, "afCheckExistTenpoMenu(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xtblWork
        apintExistTenpoMenu = 0
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afCheckExistTenpoMenu  = true
%>
<%
End Function
%>

<%
Function afGetMenuList(ByVal vMenuCode)
'************************************************************************
'*  関数名      : Function afGetMenuList
'*  機能概要    : メニュー検索
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xSqlCount
    Dim xSqlSelect
    Dim xOrderby
    Dim xTblWork()
    Dim xCntWork
    
    aplngRecordCnt = 0  '検索HIT数（画面表示数で絞ったあとの件数）
    aplngDataCount = 0  '最大HIT数（画面表示数で絞る前のCOUNT件数）

    afGetMenuList  = false
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT  "
    xSql = xSql & "   ﾒﾆｭｰCD "
    xSql = xSql & " , MAX(使用ﾒﾆｭｰ名称) AS 使用ﾒﾆｭｰ名称"
    xSql = xSql & " , COUNT(ﾒﾆｭｰCD) AS カウント "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "         ﾒﾆｭｰCD "
    xSql = xSql & "       , CASE WHEN 新予約日 > ? THEN ﾒﾆｭｰ名称"
    xSql = xSql & "         ELSE 新ﾒﾆｭｰ名称"
    xSql = xSql & "         END AS 使用ﾒﾆｭｰ名称"
    xSql = xSql & "     FROM M_ﾒﾆｭｰ WITH(NOLOCK) "

    Call xParameterList.AddVarchar(apstrTargetDay, 10)

    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    If (apintSelectSetupUnit = P_CON_DATA_KUBUN_GYOTAI) Then
        xSql = xSql & " AND 業態CD = ? "
        Call xParameterList.AddNumeric(apSelectedGyotai, 4, 0)                 '業態コード, numeric(4, 0)
        
    Elseif (apintSelectSetupUnit = P_CON_DATA_KUBUN_TENPO) Then
        xSql = xSql & " AND 業態CD = ( "
        xSql= xSql& "       SELECT 業態CD FROM M_店舗"
        xSql= xSql& "       WHERE M_店舗.企業CD = ?  "
        xSql= xSql& "       AND   M_店舗.店舗CD = ? "
        xSql= xSql& "   ) "
        
        Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)           '企業コード, numeric(8, 0)
        Call xParameterList.AddNumeric(apSelectedTenpo, 4, 0)                  '店舗コード, numeric(4, 0)
    End If

    '＊＊＊＊画面検索条件の共通設定＊＊＊＊
    Call afSetConditions(xSql, xParameterList, vMenuCode)
    
    xSql = xSql & " ) SUBTABLE "
    xSql = xSql & " GROUP BY ﾒﾆｭｰCD "

    xOrderby = " ORDER BY ﾒﾆｭｰCD ASC "
    
    xSqlCount = " SELECT COUNT(*) FROM ( " & xSql & ") SUBT1"
    Select Case cfMkArraySearchData_Param(xSqlCount, xParameterList, xCntWork, xTblWork, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = xTblWork(0,0)
    End Select
    
    
    '画面検索用データの取得
    xSqlSelect = "SELECT * FROM ( SELECT TOP 1 *, ROW_NUMBER() OVER(" & xOrderby & ") AS 行番号 FROM (" & xSql & ") SUBT1 ) SUBT2 " 
    Select Case cfMkArraySearchData_Param(xSqlSelect, xParameterList, apCntMenus, aptblMenus, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aptblMenus
        apCntMenus = 0
    Case Else
        'SQL_SUCCESS
        aplngRecordCnt = apCntMenus
    End Select
    
    Set xParameterList = Nothing
    
    afGetMenuList  = true
    
End Function

Function afGetMenuList_TenpoOnly(byVal vMenuCode)
'************************************************************************
'*  関数名      : Function afGetMenuList_TenpoOnly
'*  機能概要    : 店舗メニュー検索
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xSqlCount
    Dim xSqlSelect
    Dim xOrderby
    Dim xTblWork()
    Dim xCntWork
    Dim xlngRecordFrom
    Dim xlngRecordTo

    aplngDataCount = 0  '最大HIT数（画面表示数で絞る前のCOUNT件数）
    aplngRecordCnt = 0  '検索HIT数（画面表示数で絞ったあとの件数）
    
    afGetMenuList_TenpoOnly  = false
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT  "
    xSql = xSql & "   ﾒﾆｭｰCD "
    xSql = xSql & " , MAX(使用ﾒﾆｭｰ名称) AS 使用ﾒﾆｭｰ名称"
    xSql = xSql & " , COUNT(ﾒﾆｭｰCD) AS カウント "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "         ﾒﾆｭｰCD "
    xSql = xSql & "       , CASE WHEN 新予約日 > ? THEN ﾒﾆｭｰ名称"
    xSql = xSql & "         ELSE 新ﾒﾆｭｰ名称"
    xSql = xSql & "         END AS 使用ﾒﾆｭｰ名称"
    xSql = xSql & "     FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK) "

    Call xParameterList.AddVarchar(apstrTargetDay, 10)

    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSql = xSql & " AND 店舗CD = ? "
    Call xParameterList.AddNumeric(apSelectedTenpo, 4, 0)                      '店舗コード, numeric(4, 0)
        
    '＊＊＊＊画面検索条件の共通設定＊＊＊＊
    Call afSetConditions(xSql, xParameterList, vMenuCode)

    xSql = xSql & " ) SUBTABLE "
    xSql = xSql & " GROUP BY ﾒﾆｭｰCD "
    
    xOrderby = " ORDER BY ﾒﾆｭｰCD ASC "
    
    xSqlCount = " SELECT COUNT(*) FROM ( " & xSql & ") SUBT1"
    Select Case cfMkArraySearchData_Param(xSqlCount, xParameterList, xCntWork, xTblWork, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = xTblWork(0,0)
    End Select
    
    
    '画面検索用データの取得
    xSqlSelect = "SELECT * FROM ( SELECT TOP 1 *, ROW_NUMBER() OVER(" & xOrderby & ") AS 行番号 FROM (" & xSql & ") SUBT1 ) SUBT2 " 
    Select Case cfMkArraySearchData_Param(xSqlSelect, xParameterList, apCntMenus, aptblMenus, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aptblMenus
        apCntMenus = 0
    Case Else
        'SQL_SUCCESS
        aplngRecordCnt = apCntMenus
    End Select
    
    Set xParameterList = Nothing
    
    afGetMenuList_TenpoOnly  = true
    
End Function

Function afSetConditions(ByRef rSql, ByRef rParameterList, ByVal vMenuCode)
'************************************************************************
'*  関数名      : Function afSetConditions
'*  機能概要    : 画面検索条件をSQLに反映する処理
'*              : 引数がともに「ByRef」である点に注意！！
'*  引数        : rSql          ：作成するSQL文（作成条件を「AND」をつけて返す）
'*              : rParameterList：条件にそったパラメタ設定
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************

    afSetConditions = false

    If (vMenuCode <> "") Then
        rSql = rSql & " AND ﾒﾆｭｰCD = ? "
        Call rParameterList.AddVarchar(vMenuCode, 20)
    End If

    afSetConditions = true

End Function

%>


<%
Sub asSetInitialInformations()
'************************************************************************
'*  関数名      : Sub asSetInitialInformations()
'*  機能概要    : レイヤ表示時の初期データ設定
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '空きのパターンがあるか
    Select Case xRegistMode
    Case P_CON_REGIST_MODE_NEW, P_CON_REGIST_MODE_CPY
        If xCntInitial = 0 Then
        Else
            apintSelectSetupUnit = xTblInitial(IDX_INITIAL_DATAKUBUN, 0)
        End If
    Case P_CON_REGIST_MODE_UPD
        '更新の場合は空きがなくてもいい
        if apSelectedGyotai = "0" And apSelectedTenpo = "0" then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_KIGYO
        elseif apSelectedGyotai <> "0" Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_GYOTAI
        elseif apSelectedTenpo <>  "0" Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_TENPO
        End if
    End Select
    
    '再描画の場合は、apintSelectSetupUnitを再設定
    If (cInt(xintSearchChangedYet) <> 0) Then
        If apSelectedGyotai <> "0" Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_GYOTAI
        ElseIf apSelectedTenpo <> "0" Then
            apintSelectSetupUnit = P_CON_DATA_KUBUN_TENPO
        Else
            apintSelectSetupUnit = P_CON_DATA_KUBUN_KIGYO
        End If
    End If

    '画面上部ラジオボタン（設定選択）の選択と、それにともなうSELECTの活性非活性
    'いったんすべて「0」（未選択）
    apintDefaultKigyoKyotsu  = 0
    apintDefaultGyotaiKyotsu = 0
    apintDefaultTenpoKobetsu = 0
    xstrDisableGyotaiSelect  = "disabled"
    xstrDisableTenpoSelect   = "disabled"
    If apintSelectSetupUnit = P_CON_DATA_KUBUN_KIGYO Then
        apintDefaultKigyoKyotsu = 1
        xstrDisableGyotaiSelect = "disabled"
        xstrDisableTenpoSelect  = "disabled"
    Elseif apintSelectSetupUnit = P_CON_DATA_KUBUN_GYOTAI Then
        apintDefaultGyotaiKyotsu = 1
        xstrDisableGyotaiSelect = ""
        xstrDisableTenpoSelect  = "disabled"
    Elseif apintSelectSetupUnit = P_CON_DATA_KUBUN_TENPO Then
        apintDefaultTenpoKobetsu = 1
        xstrDisableGyotaiSelect = "disabled"
        xstrDisableTenpoSelect  = ""
    End if

    'ラジオボタン自体の活性非活性
    Dim xIdx
    xstrDisableKigyoOption   = "disabled"
    xstrDisableGyotaiOption  = "disabled"
    xstrDisableTenpoOption   = "disabled"
    For xIdx = 0 to xCntInitial - 1
        If xTblInitial(IDX_INITIAL_DATAKUBUN, xIdx) = P_CON_DATA_KUBUN_KIGYO Then
            xstrDisableKigyoOption = ""
        Elseif xTblInitial(IDX_INITIAL_DATAKUBUN, xIdx) = P_CON_DATA_KUBUN_GYOTAI Then
            xstrDisableGyotaiOption = ""
        Elseif xTblInitial(IDX_INITIAL_DATAKUBUN, xIdx) = P_CON_DATA_KUBUN_TENPO Then
            xstrDisableTenpoOption = ""
        End If
    Next
    
%>

<%
End Sub
%>


<%
Function afGetGyotaiInfo()
'************************************************************************
'*  関数名      : Sub afGetGyotaiInfo()
'*  機能概要    : 業態情報の取得（SELECTBOX用）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xSql
    Dim xParameterList
%>
<%
    afGetGyotaiInfo = False
    
    Set xParameterList = New ParameterList

    'SQLは基本でとってきたものの業態の個所そのまま
    xSql = ""
    xSql= xSql& " SELECT "
    xSql= xSql& "     2 AS ﾃﾞｰﾀ区分 "
    xSql= xSql& "   , 企業CD "
    xSql= xSql& "   , 業態CD "
    xSql= xSql& "   , M_業態.業態名称 "
    xSql= xSql& "   , 0 AS 店舗CD "
    xSql= xSql& "   , '' AS 店舗名称  "
    xSql= xSql& " FROM M_業態 WITH(NOLOCK) "
    xSql= xSql& " WHERE "
    xSql= xSql& "   企業CD = ?  "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSql= xSql& "   AND NOT EXISTS (  "
    xSql= xSql& "     SELECT "
    xSql= xSql& "       *  "
    xSql= xSql& "     FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql= xSql& "     WHERE "
    xSql= xSql& "       [M_営業日報_明細設定].[企業CD] = [M_業態].[企業CD]  "
    xSql= xSql& "       AND [M_営業日報_明細設定].[業態CD] = [M_業態].[業態CD]  "
    xSql= xSql& "       AND 店舗CD = 0 "
    xSql= xSql& "   )  "
    xSql= xSql& "   AND EXISTS (  "
    xSql= xSql& "     SELECT "
    xSql= xSql& "       *  "
    xSql= xSql& "     FROM [M_店舗] WITH(NOLOCK)  "
    xSql= xSql& "     WHERE "
    xSql= xSql& "       [M_店舗].[企業CD] = [M_業態].[企業CD]  "
    xSql= xSql& "       AND [M_店舗].[業態CD] = [M_業態].[業態CD]  "
    xSql= xSql& "       AND EXISTS ( "
    xSql= xSql& "         SELECT * FROM(  "
    xSql= xSql& cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
    xSql= xSql& "         ) AS WK_店舗  "
    xSql= xSql& "       WHERE  WK_店舗.企業CD = [M_店舗].[企業CD]  "
    xSql= xSql& "         AND WK_店舗.店舗CD = [M_店舗].[店舗CD] "
    xSql= xSql& "     ) "
    xSql= xSql& "   ) "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCntGyotaiSelect, xTblGyotaiSelect, "afGetGyotaiInfo(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTblMenuGroup
        xCntGyotaiSelect = 0
    Case Else
        'SQL_SUCCESS
        If (xRegistMode <> P_CON_REGIST_MODE_UPD And xintSearchChangedYet = 0 And apintSelectSetupUnit = P_CON_DATA_KUBUN_GYOTAI) Then
            apSelectedGyotai =xTblGyotaiSelect(IDX_INITIAL_GYOTAI_CD, 0)
            apSelectedGyotaiName =xTblGyotaiSelect(IDX_INITIAL_GYOTAI_NAME, 0)
        End if
    End Select
    xParameterList.Clear()

    afGetGyotaiInfo = True
%>
<%
End Function
%>

<%
Function afGetTenpoInfo()
'************************************************************************
'*  関数名      : Sub afGetTenpoInfo()
'*  機能概要    : 店舗情報の取得（SELECTBOX用）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xSql
    Dim xParameterList
%>
<%
    afGetTenpoInfo = False
    
    Set xParameterList = New ParameterList

    'SQLは基本でとってきたものの店舗の個所そのまま
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     3 AS ﾃﾞｰﾀ区分 "
    xSql = xSql & "   , M_店舗.企業CD "
    xSql = xSql & "   , M_店舗.業態CD "
    xSql = xSql & "   , '' AS 業態名称 "
    xSql = xSql & "   , M_店舗.店舗CD "
    xSql = xSql & "   , M_店舗.店舗名称  "
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
    xSql = xSql & " ) WK_店舗 "
    xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK) " 
    xSql = xSql & "   ON  WK_店舗.企業CD = M_店舗.企業CD "
    xSql = xSql & "   AND WK_店舗.店舗CD = M_店舗.店舗CD "
    xSql = xSql & " WHERE "
    xSql = xSql & "   WK_店舗.企業CD = ?  "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSql = xSql & "   AND NOT EXISTS (  "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       *  "
    xSql = xSql & "     FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       [M_営業日報_明細設定].[企業CD] = [M_店舗].[企業CD]  "
    xSql = xSql & "       AND M_営業日報_明細設定.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   )  "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCntTenpoSelect, xTblTenpoSelect, "afGetTenpoInfo(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTblMenuGroup
        xCntTenpoSelect = 0
    Case Else
        'SQL_SUCCESS
        If (xRegistMode <> P_CON_REGIST_MODE_UPD And xintSearchChangedYet = 0 And apintSelectSetupUnit = P_CON_DATA_KUBUN_TENPO) Then
            apSelectedTenpo =xTblTenpoSelect(IDX_INITIAL_TENPO_CD, 0)
            apSelectedTenpoName =xTblTenpoSelect(IDX_INITIAL_TENPO_NAME, 0)
        End If
    End Select
    xParameterList.Clear()

    Set xParameterList = Nothing
    
    afGetTenpoInfo = True
%>
<%
End Function
%>

<%
Function afGetMenuGroupInfo()
'************************************************************************
'*  関数名      : Sub afGetMenuGroupInfo()
'*  機能概要    : 対象ﾒﾆｭｰｸﾞﾙｰﾌﾟの情報を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xSql
    Dim xParameterList
%>
<%
    afGetMenuGroupInfo = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    'データの種類（企業、業態、店舗）の選択による分岐

    Select Case apintSelectSetupUnit
    Case P_CON_DATA_KUBUN_KIGYO
        xSql = xSql & " SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, MIN(ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称), COUNT(業態CD) FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WITH(NOLOCK) "
        xSql = xSql & " WHERE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = ? "
        Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "   (SELECT * FROM [M_店舗] WITH(NOLOCK) "
        xSql = xSql & "    WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]"
        xSql = xSql & "    AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD]"
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "    (SELECT * FROM ("
        xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
        xSql = xSql &      ") AS WK_店舗"
        xSql = xSql & "    WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & "    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
        xSql = xSql & "   )"
        xSql = xSql & " )"
        xSql = xSql & " GROUP BY 企業CD, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & " ORDER BY 企業CD, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    
    Case P_CON_DATA_KUBUN_GYOTAI
        xSql = xSql & " SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, MIN(ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称), COUNT(業態CD) FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WITH(NOLOCK) "
        xSql = xSql & " WHERE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = ? "
        Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "   (SELECT * FROM [M_店舗] WITH(NOLOCK) "
        xSql = xSql & "    WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]"
        xSql = xSql & "    AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD]"
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "    (SELECT * FROM ("
        xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
        xSql = xSql &      ") AS WK_店舗"
        xSql = xSql & "    WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & "    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
        xSql = xSql & "   )"
        xSql = xSql & " ) "
        If apSelectedGyotai <> "0" Then
            xSql = xSql & " AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = ? "
            Call xParameterList.AddNumeric(apSelectedGyotai, 4, 0)               '業態コード, numeric(4, 0)
        End If
        xSql = xSql & " GROUP BY 企業CD, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & " ORDER BY 企業CD, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    
    Case P_CON_DATA_KUBUN_TENPO
        xSql = xSql & " SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, MIN(ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称), COUNT(業態CD) FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WITH(NOLOCK) "
        xSql = xSql & " WHERE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = ? "
        Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "   (SELECT * FROM [M_店舗] WITH(NOLOCK) "
        xSql = xSql & "    WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]"
        xSql = xSql & "    AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD]"
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "    (SELECT * FROM ("
        xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
        xSql = xSql &      ") AS WK_店舗"
        xSql = xSql & "    WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & "    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
        If apSelectedTenpo <> "0" Then
            xSql = xSql & "    AND WK_店舗.店舗CD = ? "
            Call xParameterList.AddNumeric(apSelectedTenpo, 4, 0)               '店舗コード, numeric(4, 0)
        End If
        xSql = xSql & "   )"
        xSql = xSql & " )"
        xSql = xSql & " GROUP BY 企業CD, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & " ORDER BY 企業CD, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    Case Else
        afGetMenuGroupInfo = true
        xCntMenuGroup = 0
        Exit Function
    End Select

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCntMenuGroup, xTblMenuGroup, "afGetMenuGroupInfo(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTblMenuGroup
    Case Else
        'SQL_SUCCESS
    End Select
    xParameterList.Clear()
    
    Set xParameterList = Nothing

    afGetMenuGroupInfo = True
%>
<%
End Function
%>

<%
Function afGetMenuBumonInfo()
'************************************************************************
'*  関数名      : Sub afGetMenuBumonInfo()
'*  機能概要    : 対象ﾒﾆｭｰ部門の情報を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xSql
    Dim xParameterList
%>

<%
    afGetMenuBumonInfo = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    'データの種類（企業、業態、店舗）の選択による分岐
    Select Case apintSelectSetupUnit
    Case P_CON_DATA_KUBUN_KIGYO
        xSql = xSql & " SELECT ﾒﾆｭｰ部門CD, MIN(ﾒﾆｭｰ部門名称), COUNT(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)  FROM M_ﾒﾆｭｰ部門 WITH(NOLOCK) "
        xSql = xSql & " WHERE M_ﾒﾆｭｰ部門.企業CD = ? "
        Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "   (SELECT * FROM [M_店舗] WITH(NOLOCK) "
        xSql = xSql & "    WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
        xSql = xSql & "    AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "    (SELECT * FROM ("
        xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
        xSql = xSql &      ") AS WK_店舗"
        xSql = xSql & "    WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & "    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
        xSql = xSql & "   )"
        xSql = xSql & " )"
        xSql = xSql & " GROUP BY 企業CD, ﾒﾆｭｰ部門CD "
        xSql = xSql & " ORDER BY 企業CD, ﾒﾆｭｰ部門CD "
    
    Case P_CON_DATA_KUBUN_GYOTAI
        xSql = xSql & " SELECT ﾒﾆｭｰ部門CD, MIN(ﾒﾆｭｰ部門名称), COUNT(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)  FROM M_ﾒﾆｭｰ部門 WITH(NOLOCK) "
        xSql = xSql & " WHERE M_ﾒﾆｭｰ部門.企業CD = ? "
        Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "   (SELECT * FROM [M_店舗] WITH(NOLOCK) "
        xSql = xSql & "    WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
        xSql = xSql & "    AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "    (SELECT * FROM ("
        xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
        xSql = xSql &      ") AS WK_店舗"
        xSql = xSql & "    WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & "    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
        xSql = xSql & "   )"
        xSql = xSql & " )"
        If apSelectedGyotai <> "0" Then
            xSql = xSql & " AND M_ﾒﾆｭｰ部門.業態CD = ? "
            Call xParameterList.AddNumeric(apSelectedGyotai, 4, 0)               '業態コード, numeric(4, 0)
        End If
        xSql = xSql & " GROUP BY 企業CD, ﾒﾆｭｰ部門CD "
        xSql = xSql & " ORDER BY 企業CD, ﾒﾆｭｰ部門CD "
    
    Case P_CON_DATA_KUBUN_TENPO
        if apintExistTenpoMenu = 0 then
            'M_ﾒﾆｭｰ部門の使用
            xSql = xSql & " SELECT ﾒﾆｭｰ部門CD, MIN(ﾒﾆｭｰ部門名称), COUNT(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)  FROM M_ﾒﾆｭｰ部門 WITH(NOLOCK) "
            xSql = xSql & " WHERE M_ﾒﾆｭｰ部門.企業CD = ? "
            Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "   (SELECT * FROM [M_店舗] WITH(NOLOCK) "
            xSql = xSql & "    WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
            xSql = xSql & "    AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"
            xSql = xSql & "    AND EXISTS "
            xSql = xSql & "    (SELECT * FROM ("
            xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
            xSql = xSql &      ") AS WK_店舗"
            xSql = xSql & "    WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
            xSql = xSql & "    AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
            If apSelectedTenpo <> "0" Then
                xSql = xSql & "    AND WK_店舗.店舗CD = ? "
                Call xParameterList.AddNumeric(apSelectedTenpo, 4, 0)               '店舗コード, numeric(4, 0)
            End If
            xSql = xSql & "   )"
            xSql = xSql & " )"
            xSql = xSql & " GROUP BY 企業CD, ﾒﾆｭｰ部門CD "
            xSql = xSql & " ORDER BY 企業CD, ﾒﾆｭｰ部門CD "
        Else
            'M_店舗ﾒﾆｭｰ部門の使用
            xSql = xSql & " SELECT ﾒﾆｭｰ部門CD, MIN(ﾒﾆｭｰ部門名称), COUNT(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)  FROM M_店舗ﾒﾆｭｰ部門 WITH(NOLOCK) "
            xSql = xSql & " WHERE M_店舗ﾒﾆｭｰ部門.企業CD = ? "
            Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
            xSql = xSql & " AND M_店舗ﾒﾆｭｰ部門.店舗CD = ? "
            Call xParameterList.AddNumeric(apSelectedTenpo, 4, 0)                   '店舗コード, numeric(4, 0)
            xSql = xSql & " GROUP BY 企業CD, ﾒﾆｭｰ部門CD "
            xSql = xSql & " ORDER BY 企業CD, ﾒﾆｭｰ部門CD "
        End If
        
    Case Else
        afGetMenuBumonInfo = true
        xCntMenuBumon = 0
        Exit Function
        
    End Select

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCntMenuBumon, xTblMenuBumon, "afGetMenuBumonInfo(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTblMenuBumon
    Case Else
        'SQL_SUCCESS
    End Select
    xParameterList.Clear()

    Set xParameterList = Nothing

    afGetMenuBumonInfo = True
%>

<%
End Function
%>

<%
Function afGetOptionInformation()
'************************************************************************
'*  関数名      : Sub afGetOptionInformation()
'*  機能概要    : 別ﾊﾟﾀｰﾝの設定状態を取得し、使用有無、チェック有無を判断
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    '変数定義
    Dim xSql
    Dim xParameterList
    Dim xTblWork()
    Dim xCntWork
    
    xstrPattern1Disabled = ""
    xstrPattern2Disabled = ""
    xstrPattern1Checked  = "checked"
    xstrPattern2Checked  = ""
    xintSelectedPattern = 0
    
    if xCntSelected = 0 then
        if xChangePattern <> 0 then
            xintSelectedPattern = xChangePattern
        else
            xintSelectedPattern = "1"
        end if
    else
        xintSelectedPattern = xTblSelected(IDX_GET_PATTERN_CD, 0)
    end if
%>

<%
    afGetOptionInformation = False
    '新規の場合は判定不要
    If xRegistMode = P_CON_REGIST_MODE_NEW Then
        afGetOptionInformation = True
        Exit Function
    End If

    '更新の場合は、選択有無のみ
    If xRegistMode = P_CON_REGIST_MODE_UPD  Then
        If xintSelectedPattern = "1" Then
            xstrPattern1Disabled = ""
            xstrPattern2Disabled = ""
            xstrPattern1Checked  = "checked"
            xstrPattern2Checked  = ""
        Else
            xstrPattern1Disabled = ""
            xstrPattern2Disabled = ""
            xstrPattern1Checked  = ""
            xstrPattern2Checked  = "checked"
        End If
        afGetOptionInformation = True
        Exit Function
    End If
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     ﾊﾟﾀｰﾝCD "
    xSql = xSql & " FROM  M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   企業CD = ? "
    xSql = xSql & "   AND 業態CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    xSql = xSql & "   AND ﾊﾟﾀｰﾝCD <> ? "
    
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectedGyotai, 4, 0)      '業態コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apSelectedTenpo , 4, 0)      '店舗コード, numeric(4, 0)
    Call xParameterList.AddNumeric(xintSelectedPattern, 1, 0)   'パターンコード, numeric(1, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCntWork, xTblWork, "afGetOptionInformation(descriptionAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTblWork
        If xintSelectedPattern = "1" Then
            xstrPattern1Disabled = ""
            xstrPattern2Disabled = "disabled"
            xstrPattern1Checked  = "checked"
            xstrPattern2Checked  = ""
        Else
            xstrPattern1Disabled = "disabled"
            xstrPattern2Disabled = ""
            xstrPattern1Checked  = ""
            xstrPattern2Checked  = "checked"
        End If
    Case Else
        'SQL_SUCCESS
        If xintSelectedPattern = "1" Then
            xstrPattern1Disabled = ""
            xstrPattern2Disabled = ""
            xstrPattern1Checked  = "checked"
            xstrPattern2Checked  = ""
        Else
            xstrPattern1Disabled = ""
            xstrPattern2Disabled = ""
            xstrPattern1Checked  = ""
            xstrPattern2Checked  = "checked"
        End If
    End Select
    xParameterList.Clear()

    Set xParameterList = Nothing

    afGetOptionInformation = True
%>

<%
End Function
%>

<%
Sub asCreateHtml_DescriptionSelects_ForUPD()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionSelects_ForUPD()
'*  機能概要    : HTML作成（更新用）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>

    <table width="360px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
    <td class="cell_header cell_center">

    <%
    Select Case apintSelectSetupUnit
    Case P_CON_DATA_KUBUN_KIGYO
    %>
        企業共通
    <%
    Case P_CON_DATA_KUBUN_GYOTAI
    %>
        <%cwStr(apSelectedGyotaiName)%>共通
    <%
    Case P_CON_DATA_KUBUN_TENPO
    %>
        <%cwStr(apSelectedTenpoName)%>
    <%
    End Select
    %>

    </td>
    </tr>
    </table>

    
    </br>
<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionSelects()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionSelects()
'*  機能概要    : HTML作成（上部業態や店舗のSELECTBOXを含むTABLEエリア）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
    <%
    Dim xIdx    'SELECTBOXのループ用Idx
    %>

    <table width="480px" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="120px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="cell_header ">
            設定単位
        </td>
        <td class="cell_field" colspan="1">
            <span id="intSetupUnitSelect" onclick="asSetSelectorEnable();">
                <input type="radio" name="intSetupUnitSelect_Name" id="intSetupUnitSelect_1" value="<%= P_CON_DATA_KUBUN_KIGYO%>" <% cwStr(xstrDisableKigyoOption) %>
                <%=cfCompareToChecked(apintDefaultKigyoKyotsu,1)%>
                 />
                <label for="intSetupUnitSelect_1" <% cwStr(xstrDisableKigyoOption) %>>
                企業共通
                </label>
            &nbsp;
                <input type="radio" name="intSetupUnitSelect_Name" id="intSetupUnitSelect_2" value="<%= P_CON_DATA_KUBUN_GYOTAI%>" <% cwStr(xstrDisableGyotaiOption) %>
                <%=cfCompareToChecked(apintDefaultGyotaiKyotsu,1)%>
                 />
                <label for="intSetupUnitSelect_2" <% cwStr(xstrDisableGyotaiOption) %>>
                業態共通
                </label>
            &nbsp;
                <input type="radio" name="intSetupUnitSelect_Name" id="intSetupUnitSelect_3" value="<%= P_CON_DATA_KUBUN_TENPO%>" <% cwSTr(xstrDisableTenpoOption) %>
                <%=cfCompareToChecked(apintDefaultTenpoKobetsu,1)%>
                 />
                <label for="intSetupUnitSelect_3" <% cwSTr(xstrDisableTenpoOption) %>>
                店舗個別
                </label>
            </span>
            
            <%
                Dim xValueTani
                If apintDefaultKigyoKyotsu = 1 then
                    xValueTani = P_CON_DATA_KUBUN_KIGYO
                elseif apintDefaultGyotaiKyotsu = 1 then
                    xValueTani = P_CON_DATA_KUBUN_GYOTAI
                else
                    xValueTani = P_CON_DATA_KUBUN_TENPO
                end if
            %>

            <input type="hidden" id="hidSetteiTaniSelect" value="<% = xValueTani %>" />
        </td>
    </tr>
    <tr>
        <td class="cell_header_search " id="tdGyotai" onclick="asPopup_UniqueSearchLayerSecond(<% = P_CON_SEARCH_MODE_GYOTAI%>)" <% cwStr(xstrDisableGyotaiSelect)%>>
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <%
            If xstrDisableGyotaiSelect = "" Then
            %>
                <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector_Unique" />
            <%
            Else
            %>
            <%
            End If
            %>
            <input type="hidden" class="LayerTop" value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="idGyotaiSelector_Unique" name="selGyotaiUnique" class="sel_100per" <% cwStr(xstrDisableGyotaiSelect)%> onchange="asGyotaiChange();" onfocus="asGyotaiFocus();">
            <%
            For xIdx = 0 To xCntGyotaiSelect - 1
            %>
                <option value="<% = xTblGyotaiSelect(IDX_INITIAL_GYOTAI_CD, xIdx)%>" <% cwStr(cfCompareToSelected(xTblGyotaiSelect(IDX_INITIAL_GYOTAI_CD, xIdx), apSelectedGyotai)) %> ><% cwStr(xTblGyotaiSelect(IDX_INITIAL_GYOTAI_NAME, xIdx)) %></option>
            <%
            Next
            %>
            </select>
            <input type="hidden" id="hidWorkGyotai" value="<% = apSelectedGyotai%>" />
        </td>
    </tr>
    <tr>
        <td class="cell_header_search " id="tdTenpo" onclick="asPopup_UniqueSearchLayerSecond(<% = P_CON_SEARCH_MODE_TENPO%>)" <% cwStr(xstrDisableTenpoSelect)%>>
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <%
            If xstrDisableTenpoSelect = "" Then
            %>
                <input type="hidden" class="Id_SelectBox" value="intTenpo_Unique" />
            <%
            Else
            %>
            <%
            End If
            %>
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="idTenpoSelector_Unique" name="selTenpoUnique" class="sel_100per" size="1" <% cwStr(xstrDisableTenpoSelect)%> onchange="asTenpoChange();" onfocus="asTenpoFocus();">
            <%
            For xIdx = 0 To xCntTenpoSelect - 1
            %>
                <option value="<% = xTblTenpoSelect(IDX_INITIAL_TENPO_CD, xIdx)%>" <% cwStr(cfCompareToSelected(xTblTenpoSelect(IDX_INITIAL_TENPO_CD, xIdx), apSelectedTenpo)) %> ><% cwStr(xTblTenpoSelect(IDX_INITIAL_TENPO_NAME, xIdx)) %></option>
            <%
            Next
            %>
            </select>
            <input type="hidden" id="hidWorkTenpo" value="<% = apSelectedTenpo%>" />
        </td>
    </tr>
    </table>
    
    </br>
<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionDays()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionDays()
'*  機能概要    : HTML作成（日付設定個所）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>

    <table width="590px%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="50px">
            <col width="150px">
            <col width="80px">
            <col width="310px">
        </colgroup>
        <td class="cell_header ">
            ﾊﾟﾀｰﾝ
        </td>
        <td class="cell_field" nowrap>
            <span id="intPatternSelect">
            <label for="intPatternSelect_1" <%cwStr(xstrPattern1Disabled)%>>
                <input type="radio" name="intPatternSelect_Name" id="intPatternSelect_1" value="1"
                 <%cwStr(xstrPattern1Disabled)%> <%cwStr(xstrPattern1Checked)%>
                 <%
                 If xRegistMode = P_CON_REGIST_MODE_CPY Then
                 %>
                     onclick="asOpenPopupCopyLayer(<% = apSelectedGyotai%>, '<% cwStr(apSelectedGyotaiName)%>', <% = apSelectedTenpo%>, '<% cwStr(apSelectedTenpoName)%>' , 1 );"
                 <%
                 Elseif xRegistMode = P_CON_REGIST_MODE_UPD Then
                 %>
                     onclick="asOpenPopupUpdateLayer(<% = apSelectedGyotai%>, '<% cwStr(apSelectedGyotaiName)%>', <% = apSelectedTenpo%>, '<% cwStr(apSelectedTenpoName)%>' , 1 );"
                 <%
                 End If
                 %>
                 />ﾊﾟﾀｰﾝ1
            </label>
            <label for="intPatternSelect_2" <%cwStr(xstrPattern2Disabled)%>>
                <input type="radio" name="intPatternSelect_Name" id="intPatternSelect_2" value="2"
                 <%cwStr(xstrPattern2Disabled)%> <%cwStr(xstrPattern2Checked)%>
                 <%
                 If xRegistMode = P_CON_REGIST_MODE_CPY Then
                 %>
                     onclick="asOpenPopupCopyLayer(<% = apSelectedGyotai%>, '<% cwStr(apSelectedGyotaiName)%>', <% = apSelectedTenpo%>, '<% cwStr(apSelectedTenpoName)%>', 2 );"
                 <%
                 Elseif xRegistMode = P_CON_REGIST_MODE_UPD Then
                 %>
                     onclick="asOpenPopupUpdateLayer(<% = apSelectedGyotai%>, '<% cwStr(apSelectedGyotaiName)%>', <% = apSelectedTenpo%>, '<% cwStr(apSelectedTenpoName)%>' , 2 );"
                 <%
                 End If
                 %>
                 />ﾊﾟﾀｰﾝ2
            </label>
            </span>
        </td>
        
        <td class="cell_header ">
            使用開始日
        </td>
        <td class="cell_field" colspan="3">
            <%
            Dim xstrTargetDay
            Dim xDisplayFromDay_W
            
            xstrTargetDay = "0000/00/00"
            
            if xCntSelected > 0 then
                xstrTargetDay = xTblSelected(IDX_GET_USE_START_DAY, 0)
            end if
               
            xDisplayFromDay_W = "　　"
            if isDate(xstrTargetDay) Then
                xDisplayFromDay_W = "(" & WeekdayName(Weekday(xstrTargetDay), True) & ")"
            End if
            %>
            <select id="dateUpdateDateFrom_Y" aspitdate="true" onchange="afSetYoubiUse();asChangedYet();">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(xstrTargetDay), "") %>
            </select>年
            <select id="dateUpdateDateFrom_M" aspitdate="true" onchange="afSetYoubiUse();asChangedYet();">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(xstrTargetDay), "") %>
            </select>月
            <select id="dateUpdateDateFrom_D" aspitdate="true" onchange="afSetYoubiUse();asChangedYet();">
                <% Call csMakeNumberList(1, 31, 2, cfDay(xstrTargetDay), "") %>
            </select>日
            <span id="dateUpdateDateFrom_W"><% cwStr(xDisplayFromDay_W)%></span>
            <img name="imgUpdateDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　～　
        </td>

    </table>

    </br>

<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionCreateData()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionCreateData()
'*  機能概要    : HTML作成（明細出力：親）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
    <div id="divDescriptionResultOnly" class="clearfix" style="width:1060px; ">
<%
    Dim xIdxBlank
    Dim xIdxExists
    Dim xWriteLine

    '（１）固定部分（No、分類、表示項目）の作成
%>
    <div id="divMeisaiFix" style="float:left;width:660px" >
    <table class="tbl_radius tbl_shadow tbl_border">
<%
    '明細ヘッダ行出力
    Call asCreateHtml_DescriptionCreateData_Fix_Header()

    '明細レコード行出力
    For xIdxBlank = 0 To P_CON_MAX_AT_PATTERN - 1
        xWriteLine = 0
        For xIdxExists = 0 To xCntSelected - 1
            If (cInt(xTblSelected(IDX_GET_KOUMOKU_ID, xIdxExists)) = cInt(xIdxBlank + 1)) Then
                '読込データ有りの場合（更新、複写から該当明細IDが拾えた場合）
                Call asCreateHtml_DescriptionCreateData_Fix_Meisai(xIdxBlank, xIdxExists, 0)
                xWriteLine = 1
            End If
        Next
        If xWriteLine = 0 Then
            '読込データなしの場合（新規、該当明細IDが無い場合）
            Call asCreateHtml_DescriptionCreateData_Fix_Meisai(xIdxBlank, xIdxExists, 1)
        End If
    Next
%>
    </table>
    </div>
<%

    '（２）スクロール部分（単位、表示順、表示年月日）の作成
%>
    <div id="divMeisaiScroll" style="float:left; overflow-x: scroll;width:395px;" >
    <table class="tbl_radius tbl_shadow tbl_border">
<%
    '明細ヘッダ行出力
    Call asCreateHtml_DescriptionCreateData_Scroll_Header()

    '明細レコード行出力
    For xIdxBlank = 0 To P_CON_MAX_AT_PATTERN - 1
        xWriteLine = 0
        For xIdxExists = 0 To xCntSelected - 1
            If (cInt(xTblSelected(IDX_GET_KOUMOKU_ID, xIdxExists)) = cInt(xIdxBlank + 1)) Then
                '読込データ有りの場合（更新、複写から該当明細IDが拾えた場合）
                Call asCreateHtml_DescriptionCreateData_Scroll_Meisai(xIdxBlank, xIdxExists, 0)
                xWriteLine = 1
            End If
        Next
        If xWriteLine = 0 Then
            '読込データなしの場合（新規、該当明細IDが無い場合）
            Call asCreateHtml_DescriptionCreateData_Scroll_Meisai(xIdxBlank, xIdxExists, 1)
        End If
    Next
%>
    </table>
    </div>

    </div>

    <div class="font_color_red">
    <%
    If Not(xCntMenuGroup = 0 And xCntMenuBumon = 0) Then
    %>
    <label id="idMessageEnter" style="color:red">※分類がメニューの場合、メニューコード入力後にメニュー名称が表示されます。</label>
    <%
    End if
    %>
    </div>

<%
End Sub
%>


<%
Sub asCreateHtml_DescriptionCreateData_Fix_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionCreateData_Fix_Header()
'*  機能概要    : HTML作成（明細のタイトル）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>

<colgroup>
    <col width="30px"><%'タイトルなし（No）%>
    <col width="120px"><%'分類%>
    <col width="510px"><%'表示項目%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap></td>
    <td class="cell_header cell_center" nowrap>分類</td>
    <td class="cell_header cell_center" nowrap>表示項目</td>
</tr>

<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionCreateData_Scroll_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionCreateData_Scroll_Header()
'*  機能概要    : HTML作成（明細のタイトル）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>

<colgroup>
    <col width="80px"><%'単位%>
    <col width="50px"><%'表示順%>
    <col width="510px"><%'表示期間%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap>単位</td>
    <td class="cell_header cell_center" nowrap>表示順</td>
    <td class="cell_header cell_center" nowrap>表示期間</td>
</tr>

<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionCreateData_Fix_Meisai(ByVal vIdxBlank, ByVal vIdxExists, ByVal vIdxBlankFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionCreateData_Fix_Meisai()
'*  機能概要    : HTML作成（明細部）
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<%
    'ローカル変数定義
    Dim xIdx
    Dim xHiddenSelectBunrui
    Dim xHiddenLabelBunrui
    Dim xHiddenSelectMenuGroup
    Dim xHiddenSelectMenuBumon
    Dim xHiddenTextMenuName
    Dim xHiddenTextDirect

    Dim xBunrui
    Dim xMenuGroupCD
    Dim xMenuBumonCD
    Dim xMenuCD
    Dim xMenuName
    Dim xDirect
    Dim xOrderby
    Dim xUnit

    Dim xDisplayFromDay_Y
    Dim xDisplayFromDay_M
    Dim xDisplayFromDay_D
    Dim xDisplayFromDay_W
    xDisplayFromDay_W = "　　"

    Dim xDisplayToDay_Y
    Dim xDisplayToDay_M
    Dim xDisplayToDay_D
    Dim xDisplayToDay_W
    xDisplayToDay_W = "　　"

    '各オブジェクトの表示定義
    xHiddenSelectBunrui = ""
    xHiddenLabelBunrui  = "display:none;"

    xHiddenSelectMenuGroup = "display:none;"
    xHiddenSelectMenuBumon = "display:none;"
    xHiddenTextMenuName    = "display:none;"
    xHiddenTextDirect      = "display:none;"

    '分類自体のSELECT表示有無
    If (xCntMenuGroup = 0 And xCntMenuBumon = 0) Then
        xHiddenSelectBunrui = "display:none;"
        xHiddenLabelBunrui  = "display:block;"
        xHiddenTextDirect   = "display:block;"
    Else
        xHiddenSelectBunrui = "display:block;"
        xHiddenLabelBunrui  = "display:none;"
        xHiddenTextDirect   = "display:none;"
    End If
        
    If vIdxBlankFlg = 0 Then
        '各設定値の取得(空白じゃないときのみ)
        '分類値によるDISPLAY
        If xTblSelected(IDX_GET_MENUGROUP_CD, vIdxExists) <> "0" And xCntMenuGroup <> 0 Then
            xBunrui = aparrSelectBunruiID(1)
            xHiddenSelectMenuGroup = "display:block;"
        End If
        If xTblSelected(IDX_GET_MENUBUMON_CD, vIdxExists) <> "0" And xCntMenuBumon <> 0 Then
            xBunrui = aparrSelectBunruiID(2)
            xHiddenSelectMenuBumon = "display:block;"
        End If
        If xTblSelected(IDX_GET_MENU_CD, vIdxExists) <> "" And (xCntMenuGroup <> 0 Or xCntMenuBumon <> 0) Then
            xBunrui = aparrSelectBunruiID(3)
            xHiddenTextMenuName    = "display:flex;"
        End If
        If xTblSelected(IDX_GET_DIRECT, vIdxExists) <> "" Then
            xBunrui = aparrSelectBunruiID(4)
            xHiddenTextDirect      = "display:block;"
        End If
        'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
        xMenuGroupCD = xTblSelected(IDX_GET_MENUGROUP_CD, vIdxExists)
        'ﾒﾆｭｰ部門
        xMenuBumonCD = xTblSelected(IDX_GET_MENUBUMON_CD, vIdxExists)
        'ﾒﾆｭｰｺｰﾄﾞ、ﾒﾆｭｰ名
        xMenuCD   = xTblSelected(IDX_GET_MENU_CD, vIdxExists)
        xMenuName = xTblSelected(IDX_GET_MENU_NAME, vIdxExists)
        '直接入力
        xDirect = xTblSelected(IDX_GET_DIRECT, vIdxExists)
    End If
%>
<tr>
    <td class="cell_header cell_center" nowrap>
        <% = vIdxBlank + 1 %>
    </td>
    
    <td class="cell_field cell_center" nowrap>
    <%'分類%>
        <select id="idSelectBunrui_<% = vIdxBlank%>" onchange="asChangeBunrui_Happen(<% = vIdxBlank %>);asChangedYet();" style="width:95%; <%cwstr(xHiddenSelectBunrui)%>" >
        <%
        For xIdx = 0 to P_CON_BUNRUI_COUNT - 1
            %>
            <option value="<% cwStr(aparrSelectBunruiID(xIdx)) %>" <% cwStr(cfCompareToSelected(xBunrui, aparrSelectBunruiID(xIdx))) %> ><% cwStr(aparrSelectBunruiName(xIdx)) %></option>
            <%
        Next
        %>
        </select>
        <label class="cell_left" id="idLabelBunrui_<% = vIdxBlank%>" style="<%cwstr(xHiddenLabelBunrui)%>" ><% cwStr(aparrSelectBunruiName(4)) %></label>
    </td>
    
    <td class="cell_field cell_left" style="width:500px" nowrap>
    <%'表示項目%>
        <%'メニューグループ%>
        <select id="idSelectMenuGroup_<% = vIdxBlank%>" onchange="asChangedYet();" style="width:100%; <%cwstr(xHiddenSelectMenuGroup)%>" >
            <option value="0" <% cwStr(cfCompareToSelected(xMenuGroupCD, 0)) %>></option>
        <%
        Dim xstrAddEtc
        For xIdx = 0 to xCntMenuGroup - 1
            If cInt(xTblMenuGroup(IDX_MENUGROUP_COUNT,xIdx)) > 1 Then
                xstrAddEtc = "　他"
            Else
                xstrAddEtc = ""
            End If
            %>
            <option value="<% cwStr(xTblMenuGroup(IDX_MENUGROUP_CD,xIdx)) %>" <% cwStr(cfCompareToSelected(xMenuGroupCD, xTblMenuGroup(IDX_MENUGROUP_CD,xIdx))) %>>(<% cwStr(xTblMenuGroup(IDX_MENUGROUP_CD,xIdx)) %>)<% cwStr(xTblMenuGroup(IDX_MENUGROUP_NAME,xIdx)) & xstrAddEtc %></option>
            <%
        Next
        %>
        </select>

        <%'メニュー部門%>
        <select id="idSelectMenuBumon_<% = vIdxBlank%>" onchange="asChangedYet();" style="width:100%; <%cwstr(xHiddenSelectMenuBumon)%>" >
            <option value="0" <% cwStr(cfCompareToSelected(xMenuBumonCD, 0)) %>></option>
        <%
        For xIdx = 0 to xCntMenuBumon - 1
            If cInt(xTblMenuBumon(IDX_MENUBUMON_COUNT,xIdx)) > 1 Then
                xstrAddEtc = "　他"
            Else
                xstrAddEtc = ""
            End If
            %>
            <option value="<% cwStr(xTblMenuBumon(IDX_MENUBUMON_CD,xIdx)) %>" <% cwStr(cfCompareToSelected(xMenuBumonCD, xTblMenuBumon(IDX_MENUBUMON_CD,xIdx))) %>>(<% cwStr(xTblMenuBumon(IDX_MENUBUMON_CD,xIdx)) %>)<% cwStr(xTblMenuBumon(IDX_MENUBUMON_NAME,xIdx)) & xstrAddEtc %></option>
            <%
        Next
        %>
        </select>

        <%'メニューコード、メニュー名%>
        <div id="idMenuCodeAndMenuName_<% = vIdxBlank%>" style="<%cwstr(xHiddenTextMenuName)%> justify-content: space-between;">
            <div class="menuInput">
                <input type="text" id="idTextMenuCode_<% = vIdxBlank%>" value="<%cwStr(xMenuCD)%>" maxlength="14" class="txtAlphabet" style="width:120px;"
                 onchange="asChangedYet();" onfocus="asSetBeforeMenuCode(this);" onblur="asSetMenuNameAll(this);" />
                <label id="idLabelMenuName_<% = vIdxBlank%>"><% cwStr(xMenuName) %></label>
            </div>
            <div class="menuSearch">
                <input type="button" name="nameBtnMenu" id="idBtnMenu_<% = vIdxBlank %>" value="検索" onclick="afPopupMenuNameSearchByMenuCode(<% = vIdxBlank %>)" />
            </div>
        </div>
        <%'直接入力%>
        <input type="text" id="idTextDirect_<% = vIdxBlank%>" value="<%cwStr(xDirect)%>" style="width:100%; <%cwstr(xHiddenTextDirect)%>" maxlength = "50" onchange="asChangedYet();" />
    </td>
    
</tr>

<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionCreateData_Scroll_Meisai(ByVal vIdxBlank, ByVal vIdxExists, ByVal vIdxBlankFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionCreateData_Scroll_Meisai()
'*  機能概要    : HTML作成（明細部）
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<%
    'ローカル変数定義
    Dim xIdx

    Dim xOrderby
    Dim xUnit

    Dim xDisplayFromDay_Y
    Dim xDisplayFromDay_M
    Dim xDisplayFromDay_D
    Dim xDisplayFromDay_W
    xDisplayFromDay_W = "　　"

    Dim xDisplayToDay_Y
    Dim xDisplayToDay_M
    Dim xDisplayToDay_D
    Dim xDisplayToDay_W
    xDisplayToDay_W = "　　"

    If vIdxBlankFlg = 0 Then
        '単位
        xUnit = xTblSelected(IDX_GET_UNIT, vIdxExists)
        '順序
        xOrderby = xTblSelected(IDX_GET_ORDERBY, vIdxExists)
        If xOrderby = "99" Then
            xOrderby = ""
        End If
        '開始日
        xDisplayFromDay_Y = Mid(xTblSelected(IDX_GET_DISP_FROM_DAY, vIdxExists), 1, 4)
        xDisplayFromDay_M = Mid(xTblSelected(IDX_GET_DISP_FROM_DAY, vIdxExists), 6, 2)
        xDisplayFromDay_D = Mid(xTblSelected(IDX_GET_DISP_FROM_DAY, vIdxExists), 9, 4)
        if isDate(xTblSelected(IDX_GET_DISP_FROM_DAY, vIdxExists)) Then
            xDisplayFromDay_W = "(" & WeekdayName(Weekday(xTblSelected(IDX_GET_DISP_FROM_DAY, vIdxExists)), True) & ")"
        End if
        '終了日
        xDisplayToDay_Y = Mid(xTblSelected(IDX_GET_DISP_TO_DAY, vIdxExists), 1, 4)
        xDisplayToDay_M = Mid(xTblSelected(IDX_GET_DISP_TO_DAY, vIdxExists), 6, 2)
        xDisplayToDay_D = Mid(xTblSelected(IDX_GET_DISP_TO_DAY, vIdxExists), 9, 4)
        if isDate(xTblSelected(IDX_GET_DISP_TO_DAY, vIdxExists)) Then
            xDisplayToDay_W = "(" & WeekdayName(Weekday(xTblSelected(IDX_GET_DISP_TO_DAY, vIdxExists)), True) & ")"
        End if
    End If
%>
<tr>
    <td class="cell_field cell_center" nowrap >
    <%'単位%>
    <%
    %>
        <input type="text" id="idTextUnit_<% = vIdxBlank%>" value="<%cwStr(xUnit)%>" style="width:100px;" maxlength="8" size="100px" onchange="asChangedYet();" />
    </td>
    
    <td class="cell_field cell_center" nowrap >
    <%'表示順%>
        <input type="text" class="txtNum4" id="idTextOrderby_<% = vIdxBlank%>" value="<%cwStr(xOrderby)%>" maxlength="2" size="60px" onchange="asChangedYet();" />
    </td>
    
    <td class="cell_field cell_center" nowrap>
    <%'表示期間%>
        <select id="idDisplayFrom_<% = vIdxBlank%>_Y" aspitdate="true" onchange="asChangedYet();afSetYoubiFrom(<% = vIdxBlank%>);" >
            <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, xDisplayFromDay_Y, "") %>
        </select>年
        <select id="idDisplayFrom_<% = vIdxBlank%>_M" aspitdate="true" onchange="asChangedYet();afSetYoubiFrom(<% = vIdxBlank%>);" >
            <% Call csMakeNumberList(1, 12, 2, xDisplayFromDay_M, "") %>
        </select>月
        <select id="idDisplayFrom_<% = vIdxBlank%>_D" aspitdate="true" onchange="asChangedYet();afSetYoubiFrom(<% = vIdxBlank%>);" >
            <% Call csMakeNumberList(1, 31, 2, xDisplayFromDay_D, "") %>
        </select>日
        <span id="idDisplayFrom_<% = vIdxBlank%>_W" style="width:27px"><% cwStr(xDisplayFromDay_W) %></span>
        <img name="imgDisplayDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" onclick="asDisplayDateFromClick(<%= vIdxBlank %>);"/>
        <input type="hidden" id="hidDisplayDateFrom_<% = vIdxBlank%>" value="<%cfDay(apdateDisplayDateFrom(vIdxBlank))%>" />

        ～

        <select id="idDisplayTo_<% = vIdxBlank%>_Y" aspitdate="true" onchange="asChangedYet();afSetYoubiTo(<% = vIdxBlank%>);" >
            <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, xDisplayToDay_Y, "") %>
        </select>年
        <select id="idDisplayTo_<% = vIdxBlank%>_M" aspitdate="true" onchange="asChangedYet();afSetYoubiTo(<% = vIdxBlank%>);" >
            <% Call csMakeNumberList(1, 12, 2, xDisplayToDay_M, "") %>
        </select>月
        <select id="idDisplayTo_<% = vIdxBlank%>_D" aspitdate="true" onchange="asChangedYet();afSetYoubiTo(<% = vIdxBlank%>);" >
            <% Call csMakeNumberList(1, 31, 2, xDisplayToDay_D, "") %>
        </select>日
        <span id="idDisplayTo_<% = vIdxBlank%>_W" style="width:27px"><% cwStr(xDisplayToDay_W) %></span>
        
        <img name="imgDisplayDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" onclick="asDisplayDateToClick(<%= vIdxBlank %>);"/>
        <input type="hidden" id="hidDisplayDateTo_<% = vIdxBlank%>" value="<%cfDay(apdateDisplayDateTo(vIdxBlank))%>"  />
    </td>
    <input type="hidden" id="hidSelectedDisplayDataFrom" value="" />
    <input type="hidden" id="hidSelectedDisplayDataTo" value="" />
</tr>

<%
End Sub
%>


<%
Sub asCreateHtml_DescriptionCreateData_Hidden()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionCreateData_Hidden()
'*  機能概要    : HTML作成（HIDDEN）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>

<input type="hidden" id="hidInsertLayerResult" value="<% = apintResultCode %>" />
<input type="hidden" id="hidInsertLayerLineCount" value="10" />

<%'メニューコードのフォーカスあたった際の値と、抜ける際の値。onfocusとonblurで設定すること'%>
<input type="hidden" id="hidMenuCodeBefore" value="" />
<input type="hidden" id="hidMenuCodeAfter" value="" />

<input type="hidden" id="hidRegistGyotaiCode" value=<% = apSelectedGyotai%> />
<input type="hidden" id="hidRegistTenpoCode" value=<% = apSelectedTenpo%> />
<input type="hidden" id="hidRegistPossibleCount" value=<% = xCntInitial%> />

<input type="hidden" id="hidSelectedPattern" value=<% = xintSelectedpattern%> />

<input type="hidden" id="hidDisplayDeleteButton" value=<% = xCntSelected%> />

<input type="hidden" id="hidSelectedLine" value="" />

<input type="hidden" id="hidChangedYet" value="0" />
<input type="hidden" id="hidSearchChangedYet" value="0" />

<input type="hidden" id="hidCntMenuGroup" value="<% = xCntMenuGroup %>" />
<input type="hidden" id="hidCntMenuBumon" value="<% = xCntMenuBumon %>" />

<input type="hidden" id="hidDispdayFrom" value="" />
<input type="hidden" id="hidDispdayTo" value="" />

<%
End Sub
%>

<%
Sub asCreateHtml_ResultMessage_Layer(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessage_Layer
'*  機能概要    : 結果メッセージ表示HTMLを出力(レイヤ用に小さめ)
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
<div style="width:1100px; margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" style=" text-align:center; ">
        <%= vMessage %>
    </div>
</div>
<%
End Sub
%>

