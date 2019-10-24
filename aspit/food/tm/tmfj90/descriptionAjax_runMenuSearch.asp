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
'*  ファイル名  : descriptionAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Const IDX_MENU_CD              = 0
    Const IDX_MENU_NAME            = 1
    Const IDX_MENU_COUNT           = 2

    'Const IDX_MENU_RESERVE_DAY     = 2
    'Const IDX_MENU_NEW_NAME        = 3
    'Const IDX_MENU_NEW_RESERVE_DAY = 4

    'Ajax内変数定義
    Dim apstrMenuSearch_targetDayYMD
    Dim apintMenuSearch_SelDisplayCount
    
    Dim apintRegistMode  '１：新規、２：更新、３：複写
    
    Dim apintSetupUnit   '０：企業、１：業態、２：店舗
    
    Dim apintGyotaiCd
    Dim apintTenpoCd
    
    Dim aptblMenus()
    Dim apCntMenus
    
    Dim apstrMenuCdFrom
    Dim apstrMenuCdTo
    Dim apstrMenuCdMulti
    Dim apstrMenuName
    Dim apintMenuRadio
    
    Dim apstrTargetDay
    Dim apstrUseDay
    
    Dim apintMenu_CurrentPage
    
    Dim apintExistTenpoMenu  '0：なし、1：あり

    Dim apintMaxPage            '総ページ数
    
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
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrTargetDay              = apRequestDataMap.GetStrNullToDefault("idMenuSearch_TargetDay", "")

    Dim xintMode            'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xstrLogonUserId     'ログオンユーザID
    Dim xintTenpoKubun      '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay        '基点日
    Dim xlngSelKigyoCd      '選択企業CD

    xintMode                    = apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
    xlngLogonKigyoCd            = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCd", 0)
    xstrLogonUserId             = apRequestDataMap.GetStr("idSelect_Common_LogonUserId")
    xintTenpoKubun              = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun", 9)
    xstrKitenDay                = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    xlngSelKigyoCd              = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCode", 0)
    
    if isDate(apstrTargetDay) Then
        apstrTargetDay = apstrTargetDay
    else
        apstrTargetDay = Mid(apstrWorkCreateDate, 1, 10)
    end if

    apstrUseDay = apRequestDataMap.GetStrNullToDefault("dateUpdateDateFrom", "")
    If isDate(apstrUseDay) = false Then
        apstruseDay = Mid(cfSetDatetime(), 1, 10)
    End If
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------------
    '固有情報の取得（DataMapより）
    '--------------------------------------------------------
    If afSet_NeedItems() Then
    
    End If
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If afMain_Select() Then

    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    
    If (apCntMenus = 0) Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    Call asCreateHtml_MenuSearch_ResultAll()

    Set apRequestDataMap = Nothing

    Call csOutputLogDebug("MAIN(descriptionAjax_menusearchLayer.asp)", "【メニュー検索表示Ajax終了】" , apblnConst_DebugMode)
    

Function afSet_NeedItems()
'************************************************************************
'*  関数名      : Function afSet_NeedItems()
'*  機能概要    : POSTデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    afSet_NeedItems = false

    apintRegistMode = apRequestDataMap.GetInt("hidRegistMode", 0)
    
    If apintRegistMode = P_CON_REGIST_MODE_UPD Then
        '更新の場合は、hiddenからもってくる
        apintGyotaiCd  = apRequestDataMap.GetInt("hidSelectedGyotai", 0)
        apintTenpoCd   = apRequestDataMap.GetInt("hidSelectedTenpo", 0)
        
        If apintGyotaiCd = 0 and apintTenpoCd = 0 Then
            apintSetupUnit = P_CON_DATA_KUBUN_KIGYO
        ElseIf apintGyotaiCd <> 0 Then
            apintSetupUnit = P_CON_DATA_KUBUN_GYOTAI
        ElseIf apintTenpoCd <> 0 Then
            apintSetupUnit = P_CON_DATA_KUBUN_TENPO
        End If

    Else
        '新規、複写の場合は、画面設置各オブジェクトからもってくる
        apintGyotaiCd  = 0
        apintTenpoCd   = 0
        apintSetupUnit = apRequestDataMap.GetInt("intSetupUnitSelect_Name", 0)
        If (apintSetupUnit = P_CON_DATA_KUBUN_GYOTAI) Then
            apintGyotaiCd  = apRequestDataMap.GetInt("idGyotaiSelector_Unique", 0)
        Elseif (apintSetupUnit = P_CON_DATA_KUBUN_TENPO) Then
            apintTenpoCd   = apRequestDataMap.GetInt("idTenpoSelector_Unique", 0)
        End If

    End If
    
    '画面検索条件
    apstrMenuCdFrom  = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_CodeFrom", "")
    apstrMenuCdTo    = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_CodeTo", "")
    apstrMenuCdMulti = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_CodeMulti", "")
    apstrMenuName    = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_Name", "")
    
    Dim xbolWorkMode_0
    Dim xbolWorkMode_1
    Dim xbolWorkMode_2
    Dim xbolWorkMode_3
    xbolWorkMode_0 = apRequestDataMap.GetStr("hidMenuSearchCondition_SearchMode_0")
    xbolWorkMode_1 = apRequestDataMap.GetStr("hidMenuSearchCondition_SearchMode_1")
    xbolWorkMode_2 = apRequestDataMap.GetStr("hidMenuSearchCondition_SearchMode_2")
    xbolWorkMode_3 = apRequestDataMap.GetStr("hidMenuSearchCondition_SearchMode_3")

    if xbolWorkMode_0 = "true" then
        apintMenuRadio   = P_CON_SEARCH_MODE_FROM
    elseif xbolWorkMode_1 = "true" then
        apintMenuRadio   = P_CON_SEARCH_MODE_MULTI
    elseif xbolWorkMode_2 = "true" then
        apintMenuRadio   = P_CON_SEARCH_MODE_MATCHLEFT
    elseif xbolWorkMode_3 = "true" then
        apintMenuRadio   = P_CON_SEARCH_MODE_SCOPE
    else 
        apintMenuRadio   = P_CON_SEARCH_MODE_FROM
    end if
    
    apintDisplayCount = apRequestDataMap.GetInt("idMenuSearch_SelDisplayCount", 10)
    apintMenu_CurrentPage  = apRequestDataMap.GetInt("hidMenuSearchSearchCurrentPage", 1)

    afSet_NeedItems = true
    
End Function
    
Function afMain_Select()
'************************************************************************
'*  関数名      : Function afMain_Select()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afMain_Select = False
    
    '--------------------------------------------------------
    ' データ取得
    '--------------------------------------------------------
    If Not afCheckExistTenpoMenu() Then
        Exit Function
    End If

    If (apintExistTenpoMenu = 0) Then
        If Not afGetMenuList() Then
            Exit Function
        End If
    Else
        If Not afGetMenuList_TenpoOnly() Then
            Exit Function
        End If
    End If
    
    afMain_Select = True
    
End Function


Function afCheckExistTenpoMenu()
'************************************************************************
'*  関数名      : Function afCheckExistTenpoMenu
'*  機能概要    : M_店舗ﾒﾆｭｰの存在有無
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xtblWork()
    
    afCheckExistTenpoMenu  = false

    '店舗指定じゃない場合は、チェック不要
    if apintTenpoCd = 0 Then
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
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                      '店舗コード, numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintExistTenpoMenu, xtblWork, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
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
End Function


Function afGetMenuList()
'************************************************************************
'*  関数名      : Function afGetMenuList
'*  機能概要    : メニューデータ取得（M_ﾒﾆｭｰ）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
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
    If (apintSetupUnit = P_CON_DATA_KUBUN_GYOTAI) Then
        xSql = xSql & " AND 業態CD = ? "
        Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0)                 '業態コード, numeric(4, 0)
        
    Elseif (apintSetupUnit = P_CON_DATA_KUBUN_TENPO) Then
        xSql = xSql & " AND 業態CD = ( "
        xSql= xSql& "       SELECT 業態CD FROM M_店舗"
        xSql= xSql& "       WHERE M_店舗.企業CD = ?  "
        xSql= xSql& "       AND   M_店舗.店舗CD = ? "
        xSql= xSql& "   ) "
        
        Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)           '企業コード, numeric(8, 0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                  '店舗コード, numeric(4, 0)
    End If

    '＊＊＊＊画面検索条件の共通設定＊＊＊＊
    Call afSetConditions(xSql, xParameterList)

    xSql = xSql & " ) SUBTABLE "
    xSql = xSql & " GROUP BY ﾒﾆｭｰCD "
    
    xOrderby = " ORDER BY ﾒﾆｭｰCD ASC "

    '全HIT件数の取得
    xlngRecordFrom = apintDisplayCount * (apintMenu_CurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintMenu_CurrentPage
    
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
    xSqlSelect = "SELECT * FROM ( SELECT *, ROW_NUMBER() OVER(" & xOrderby & ") AS 行番号 FROM (" & xSql & ") SUBT1 ) SUBT2 WHERE 行番号 BETWEEN ? AND ? " & xOrderby
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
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

Function afGetMenuList_TenpoOnly()
'************************************************************************
'*  関数名      : Function afGetMenuList_TenpoOnly
'*  機能概要    : メニューデータ取得（M_店舗ﾒﾆｭｰ）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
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
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                      '店舗コード, numeric(4, 0)

    '＊＊＊＊画面検索条件の共通設定＊＊＊＊
    Call afSetConditions(xSql, xParameterList)

    xSql = xSql & " ) SUBTABLE "
    xSql = xSql & " GROUP BY ﾒﾆｭｰCD "
    
    xOrderby = " ORDER BY ﾒﾆｭｰCD ASC "
    
    '全HIT件数の取得
    xlngRecordFrom = apintDisplayCount * (apintMenu_CurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintMenu_CurrentPage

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
    xSqlSelect = "SELECT * FROM ( SELECT *, ROW_NUMBER() OVER(" & xOrderby & ") AS 行番号 FROM (" & xSql & ") SUBT1 ) SUBT2 WHERE 行番号 BETWEEN ? AND ? " & xOrderby
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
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


Function afSetConditions(ByRef rSql, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afSetConditions
'*  機能概要    : 画面検索条件をSQLに反映する処理
'*              : 引数がともに「ByRef」である点に注意！！
'*  引数        : rSql          ：作成するSQL文（作成条件を「AND」をつけて返す）
'*              : rParameterList：条件にそったパラメタ設定
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    afSetConditions = false

    Select Case apintMenuRadio
    Case P_CON_SEARCH_MODE_FROM
        If apstrMenuCdFrom <> "" Then
            rSql = rSql & " AND ﾒﾆｭｰCD = ? "
            Call rParameterList.AddVarchar(apstrMenuCdFrom, 20)
        End If
    Case P_CON_SEARCH_MODE_MULTI
        Dim xMenuList
        Dim xIdx
        Dim xstrConditionMenu
        Dim xworkMenuCdMulti
        
        'マルチのテキストボックス内、改行コードをコンマに置き換えて、それでSPLIT実施
        xworkMenuCdMulti = apstrMenuCdMulti
        xworkMenuCdMulti = Replace(xworkMenuCdMulti, vbCrLf, ",")
        xworkMenuCdMulti = Replace(xworkMenuCdMulti, vbCr, ",")
        xworkMenuCdMulti = Replace(xworkMenuCdMulti, vbLf, ",")
        xMenuList = split(xworkMenuCdMulti, ",")
        
        for xIdx = 0 to ubound(xMenuList)
            xMenuList(xIdx) = Trim(xMenuList(xIdx))
            if xMenuList(xIdx) <> "" then
                'コード指定なしは不要
                if xstrConditionMenu = "" then
                    xstrConditionMenu = "?"
                else
                    xstrConditionMenu = xstrConditionMenu & ",?"
                end if
            end if
        next
        if xstrConditionMenu <> "" then
            rSql = rSql & " AND "
            rSql = rSql & " ﾒﾆｭｰCD in (" & xstrConditionMenu & ") "
            for xIdx = 0 to ubound(xMenuList)
                if xMenuList(xIdx) <> "" then
                    Call rParameterList.AddVarchar(xMenuList(xIdx), 20)             'メニューコード, varchar(20)
                end if
            next
        end if
    Case P_CON_SEARCH_MODE_MATCHLEFT
        If apstrMenuCdFrom <> "" Then
            rSql = rSql & " AND ﾒﾆｭｰCD LIKE ? "
            Call rParameterList.AddVarchar(apstrMenuCdFrom & "%", 20)
        End If
    Case P_CON_SEARCH_MODE_SCOPE
        If apstrMenuCdFrom <> "" Then
            rSql = rSql & " AND ﾒﾆｭｰCD >= ? "
            Call rParameterList.AddVarchar(apstrMenuCdFrom, 20)
        End If
        If apstrMenuCdTo <> "" Then
            rSql = rSql & " AND ﾒﾆｭｰCD <= ? "
            Call rParameterList.AddVarchar(apstrMenuCdTo, 20)
        End If
    End Select
    
    If apstrMenuName <> "" Then
        rSql = rSql & " AND ﾒﾆｭｰ名称 LIKE ? "
        Call rParameterList.AddVarchar("%" & apstrMenuName & "%", 20)
    End If
    
    rSql = rSql & " AND 終了日 >= ?"
    Call rParameterList.AddVarchar(apstrTargetDay, 10)

    rSql = rSql & " AND 予約日 <= ?"
    Call rParameterList.AddVarchar(apstrTargetDay, 10)
    
    afSetConditions = true

End Function

%>

<%
Sub asCreateHtml_MenuSearch_ResultAll()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuSearch_ResultHeader()
'*  機能概要    : HTML作成（メイン）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>

<%
    Call asCreateHtml_MenuSearch_ResultHeader()
%>

    <table id="tblMenuSearchResult">
    <colgroup>
        <col width="100px"><%'メニューコード%>
        <col width="490px"><%'メニュー名称%>
        <col width="125px"><%'選択ボタン%>
    </colgroup>
    <tr>
        <td class="cell_header cell_center" nowrap>ﾒﾆｭｰｺｰﾄﾞ</td>
        <td class="cell_header cell_center" nowrap>ﾒﾆｭｰ名称</td>
        <td class="cell_header cell_center" nowrap>選択</td>
    </tr>
<%  
    Dim xIdx
    For xIdx = 0 To apCntMenus - 1 
        asCreateHtml_MenuSearch_ResultMeisai(xIdx)
    Next
%>
    </table>
<%
    Call asCreateHtml_DescriptionMenuSearch_Hidden()
%>
<%
End Sub
%>

<%
Sub asCreateHtml_MenuSearch_ResultHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuSearch_ResultHeader()
'*  機能概要    : HTML作成（メイン）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
    <%
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    apintMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    
    If apintMenu_CurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If

    If aplngRecordCnt > 0 And apintMenu_CurrentPage < apintMaxPage Then
        xVisibleBtnNext = "visible"
    End If
    
    %>

    <table id="tblPageButtons" align="center">
    <tr>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MenuSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_MenuSearch(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MenuSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_MenuSearch(this);" />
        </td>
        <td width="140px" class="cell_center">
            <select id="intCurrentPage_MenuSearch" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MenuSearch(this);">
            <% If aplngRecordCnt > 0 Then %>
            <%  For xIdx = 1 To apintMaxPage %>
                <option value="<% =xIdx %>" <% cwStr(cfCompareToSelected(xIdx, apintMenu_CurrentPage)) %>><% cwStr(xIdx) %></option>
            <%  Next %>
            <% Else %>
                <option value="0" selected>0</option>
            <% End If %>
            </select>
            /<% cwStr(apintMaxPage) %>ページ
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MenuSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
             onclick="asReDisplay_MenuSearch(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MenuSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_MenuSearch(this);" />
        </td>
    </tr>
    </table>
<%
End Sub
%>

<%
Sub asCreateHtml_MenuSearch_ResultMeisai(vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuSearch_ResultMeisai()
'*  機能概要    : HTML作成（メイン）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xstrOutputMenuName
    
    '新旧を判断してのメニュー名選定
    '注意！使用するメニュー名は常に「使用開始日」基準で新旧いずれかを判断する
    If (apTblMenus(IDX_MENU_COUNT, vIdx) > 1) Then
        xstrOutputMenuName = aptblMenus(IDX_MENU_NAME, vIdx) & "　他"
    Else
        xstrOutputMenuName = aptblMenus(IDX_MENU_NAME, vIdx)
    End If
%>
    <tr>
        <td class="cell_field cell_right">
            <label id="idMenuSearch_Result_LabelMenuCode_<% = vIdx%>" ><% cwStr(aptblMenus(IDX_MENU_CD, vIdx)) %></label>
        </td>
        <td class="cell_field cell_left">
            <label id="idMenuSearch_Result_LabelMenuName_<% = vIdx%>" ><% cwStr(xstrOutputMenuName) %></label>
        </td>
        <td class="cell_field cell_center">
            <img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" name="idMenuSearch_Result_LabelMenuName_<%= vIdx%>" class="img_button" alt="設定"
             onclick="asSelectMenu(<% = vIdx %>)" />
        </td>
    </tr>
<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionMenuSearch_Hidden()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionMenuSearch_Hidden()
'*  機能概要    : HTML作成（HIDDEN）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>


<input type="hidden" id="hidMenuSearchSearchResult" value="<% = apintResultCode%>" />
<input type="hidden" id="hidMenuSearchSearchDataCount" value="10" />

<input type="hidden" id="hidMenuSearchSearchCurrentPage" value="<% cwStr(apintMenu_CurrentPage) %>" />
<input type="hidden" id="hidMenuSearchSearchMaxPage"     value="<% cwStr(apintMaxPage) %>" />

<%
End Sub
%>


