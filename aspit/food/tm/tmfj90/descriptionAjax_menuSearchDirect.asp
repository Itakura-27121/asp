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
'*  ファイル名  : descriptionAjax_menuSearchDirect.asp
'*  機能概要    : 検索ウィンドウを介さずに、直接メニュー名を取得する
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'*              : Rev 22.4.18 No.362 営業コメント入力設定マスタ明細増対応（help-7651） by 川上
'************************************************************************
    
    Const IDX_MENU_CD    = 0
    Const IDX_MENU_NAME  = 1
    Const IDX_MENU_COUNT = 2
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
    
    Dim apstrMenuCd
    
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
    
    Dim apTblMenuCode()
    ReDim apTblMenuCode(P_CON_MAX_AT_PATTERN) 
    Dim apTblMenuName()
    ReDim apTblMenuName(P_CON_MAX_AT_PATTERN) 
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    Call csOutputLogDebug("MAIN(descriptionAjax_menuSearchDirect.asp)", "【直接メニュー検索開始】" , apblnConst_DebugMode)
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrTargetDay              = apRequestDataMap.GetStrNullToDefault("dateUpdateDateFrom", "")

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
    Call asCreateJSON_MeisaiUpdate()
    
    Set apRequestDataMap = Nothing

    Call csOutputLogDebug("MAIN(descriptionAjax_menusearchDirect.asp)", "【直接メニュー検索終了】" , apblnConst_DebugMode)
    


Function afSet_NeedItems()
'************************************************************************
'*  関数名      : Function afSet_NeedItems()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
        apintSetupUnit = apRequestDataMap.GetInt("intSetupUnitSelect_Name", 0)
        apintGyotaiCd  = apRequestDataMap.GetInt("idGyotaiSelector_Unique", 0)
        apintTenpoCd   = apRequestDataMap.GetInt("idTenpoSelector_Unique", 0)

    End If
    
    '画面検索条件
    apstrMenuCdFrom  = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_CodeFrom", "")
    apstrMenuCdTo    = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_CodeTo", "")
    apstrMenuCdMulti = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_CodeMulti", "")
    apstrMenuName    = apRequestDataMap.GetStrNullToDefault("hidMenuSearchCondition_Name", "")
    
    apintDisplayCount      = apRequestDataMap.GetInt("idMenuSearch_SelDisplayCount", 10)
    apintMenu_CurrentPage  = apRequestDataMap.GetInt("hidMenuSearchSearchCurrentPage", 1)
    'apstrMenuCd            = apRequestDataMap.GetStrNullToDefault("hidInputMenuCode", "")
    
    'ﾒﾆｭｰｺｰﾄﾞ
    Dim xIdx
    for xIdx = 0 to P_CON_MAX_AT_PATTERN - 1
        apTblMenuCode(xIdx) = apRequestDataMap.GetStrNullToDefault("idTextMenuCode_" & xIdx, "")
        Call csOutputLogDebug("MAIN(descriptionAjax_menusearchLayer.asp)", "【apTblMenuCode(xIdx)】" & apTblMenuCode(xIdx), apblnConst_DebugMode)
    Next
    
    afSet_NeedItems = true
    
End Function

Function afMain_Select()
'************************************************************************
'*  関数名      : Function afMain_Select()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
    
    afMain_Select = False
    
    '--------------------------------------------------------
    ' データ取得
    '--------------------------------------------------------
    If Not afCheckExistTenpoMenu() Then
        Exit Function
    End If
    
    Dim xIdx
    For xIdx = 0 to P_CON_MAX_AT_PATTERN - 1
        If apTblMenuCode(xIdx) <> "" Then
            If (apintExistTenpoMenu = 0) Then
                If Not afGetMenuList(apTblMenuCode(xIdx)) Then
                    Exit Function
                End If
            Else
                If Not afGetMenuList_TenpoOnly(apTblMenuCode(xIdx)) Then
                    Exit Function
                End If
            End If
            If apCntMenus = 1 Then
                apTblMenuName(xIdx) = aptblMenus(IDX_MENU_NAME, 0)
                'メニュー名使用の新旧判断基準はあくまで「使用開始日」
                If (apTblMenus(IDX_MENU_COUNT, 0) > 1) Then
                    apTblMenuName(xIdx) = apTblMenuName(xIdx) & "　他"
                End If
            End If
        End If
    Next
    
    afMain_Select = True
    
End Function

Function afCheckExistTenpoMenu()
'************************************************************************
'*  関数名      : Function afCheckExistTenpoMenu
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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

Function afGetMenuList_TenpoOnly(ByVal vMenuCode)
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
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                      '店舗コード, numeric(4, 0)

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

    '条件は「メニューコード」のみ（予約日、終了日は見ない：終わってるメニュー、始まる前のメニューでも必要なため）
    If (vMenuCode <> "") Then
        rSql = rSql & " AND ﾒﾆｭｰCD = ? "
        Call rParameterList.AddVarchar(vMenuCode, 20)
    End If

    afSetConditions = true

End Function



Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
    Dim xMessage
    Dim xMenuName
    Dim xIdx
    
    Call csOutputLogDebug("MAIN(descriptionAjax_menusearchLayer.asp)", "【apintResultCode】" & apintResultCode, apblnConst_DebugMode)

    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が完了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_DUPLICATE
        '"コード「{1}」は登録済みです。"
        xMessage = Replace(Replace(MSG_ERR042, "{0}", ""), "{1}", apRequestDataMap.GetLng("lngPrototypeCode_Insert", 0))
    Case P_CON_DUPLICATE_DAYS
        '"日付は登録済みです。"
        xMessage = "パターン" & apPatternOther & "の使用開始日と重なります。使用開始日を変更してください。"
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
<%
    For xIdx = 0 to P_CON_MAX_AT_PATTERN - 1
%>
        ,"strResultMenuName<%cwStr(xIdx)%>" : "<% cwStr(apTblMenuName(xIdx)) %>"
<%
    Next
%>
}
<%
End Sub
%>

