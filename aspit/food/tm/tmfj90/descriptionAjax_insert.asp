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
'*  ファイル名  : descriptionAjax_insert.asp
'*  機能概要    : 登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    Const IDX_OTHER_PATTERN_START_DATE = 0      'ﾊﾟﾀｰﾝ使用開始日
    Const IDX_OTHER_PATTERN_END_DATE   = 1      'ﾊﾟﾀｰﾝ使用終了日
    
    Dim apintRegistMode
    
    Dim apintSetupUnitSelect
    Dim apintGyotaiCD
    Dim apintTenpoCD
    Dim apstrUseDate

    Dim apPatternMy
    Dim apPatternOther
    
    Dim apintOtherPatternCnt
    Dim aptblOtherPatternTable()

    Dim apstrYesterday
    Dim apstrOtherPatternStartDate

    Dim apRcdCount
    Dim apInsertTotal

    Call csOutputLogDebug("Main(categoryAjax_insert.asp)", "処理開始" , apblnConst_DebugMode)

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName         = apRequestDataMap.GetStr("strLogName")
    apintResultCode      = G_CON_RESULT_CODE_SUCCESSFUL

    Call csOutputLogDebug("Main(categoryAjax_insert.asp)", "ログ名：" & apRequestDataMap.GetStr("strLogName") , apblnConst_DebugMode)

    Dim xIdx
    For xIdx = 0 to P_CON_MAX_AT_PATTERN - 1
        apdateDisplayDateFrom(xIdx) = apRequestDataMap.GetStr("idDisplayFrom_" & xIdx)
        Call csOutputLogDebug("Main(categoryAjax_update.asp)", "apdateDisplayDateFrom：" & xIdx & " : " & apdateDisplayDateFrom(xIdx), apblnConst_DebugMode)
    Next

    apintSetupUnitSelect = apRequestDataMap.GetInt("intSetupUnitSelect_Name", 0)
    
    '業態コード、店舗コードは「選択されているときのみ」取得（未取得時はゼロ設定）
    apintGyotaiCD = 0
    apintTenpoCD = 0
    
    apintRegistMode = apRequestDataMap.GetInt("hidRegistMode", 1)
    If apintRegistMode = P_CON_REGIST_MODE_UPD Then
        apintGyotaiCD = apRequestDataMap.GetInt("hidSelectedGyotai", 0)
        apintTenpoCD = apRequestDataMap.GetInt("hidSelectedTenpo", 0)
        apintSetupUnitSelect = apRequestDataMap.GetInt("hidSetteiTaniSelect", 0)
    Else
        If (apintSetupUnitSelect = P_CON_DATA_KUBUN_GYOTAI) Then
            apintGyotaiCD = apRequestDataMap.GetInt("idGyotaiSelector_Unique", 0)
        Elseif (apintSetupUnitSelect = P_CON_DATA_KUBUN_TENPO) Then
            apintTenpoCD  = apRequestDataMap.GetInt("idTenpoSelector_Unique", 0)
        End if
    End If

    Call csOutputLogDebug("Main(descriptionAjax_insert.asp)", "apintRegistMode：" & apintRegistMode , apblnConst_DebugMode)
    Call csOutputLogDebug("Main(descriptionAjax_insert.asp)", "apintGyotaiCD：" & apintGyotaiCD , apblnConst_DebugMode)
    Call csOutputLogDebug("Main(descriptionAjax_insert.asp)", "apintTenpoCD：" & apintTenpoCD , apblnConst_DebugMode)
    Call csOutputLogDebug("Main(descriptionAjax_insert.asp)", "apintSetupUnitSelect：" & apintSetupUnitSelect , apblnConst_DebugMode)

    apstrUseDate         = apRequestDataMap.GetStrNullToDefault("dateUpdateDateFrom", "0000/00/00")

    If (IsDate(apstrUseDate) = false) Then
        apstrUseDate = "0000/00/00"
    End If
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())

    '必要データをDataMapから取得
    apPatternMy = apRequestDataMap.GetInt("intPatternSelect_Name", 1)
    if apPatternMy = 1 then
        apPatternOther = 2
    else
        apPatternOther = 1
    End if
    Call csOutputLogDebug("Main(descriptionAjax_insert.asp)", "apPatternMy：" & apPatternMy , apblnConst_DebugMode)

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' 事前処理（別パターンの存在チェック）
    '--------------------------------------------------
    If Not afGet_OtherPatternInfo() Then
    End If

    Call asSet_DateInformation()
    
    '--------------------------------------------------------
    ' 重複チェック
    '--------------------------------------------------------
    If Not afCheck_DateDuplicate() Then
        '別パターンと開始日重複
        apintResultCode = P_CON_DUPLICATE_DAYS
    Else
        '--------------------------------------------------
        ' メイン処理
        '--------------------------------------------------
        objConn.BeginTrans
        If afMain_Insert() Then
            objConn.CommitTrans
        Else
            objConn.RollbackTrans
        End If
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
    

Function afGet_OtherPatternInfo()
'************************************************************************
'*  関数名      : Function afGet_OtherPatternInfo()
'*  機能概要    : 事前処理／同一対象の別パターン情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xSql
    Dim xParameterList

    afGet_OtherPatternInfo = false
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql + " SELECT "
    xSql = xSql + "   TOP 1  "
    xSql = xSql + "     ﾊﾟﾀｰﾝ使用開始日 "
    xSql = xSql + "   , ﾊﾟﾀｰﾝ使用終了日 "
    xSql = xSql + " FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql + " WHERE "
    xSql = xSql + "   企業CD = ? "
    xSql = xSql + "   AND 業態CD = ? "
    xSql = xSql + "   AND 店舗CD = ? "
    xSql = xSql + "   AND ﾊﾟﾀｰﾝCD = ? "
    
    'パラメタ設定
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apintGyotaiCD, 4, 0)                     '業態コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)                      '店舗コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apPatternOther, 1, 0)                    'パターンコード（自分じゃないほう）, numeric(1, 0)

    'SQL文
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintOtherPatternCnt, aptblOtherPatternTable, "afGet_OtherPatternInfo(descriptionAjax_insert.asp)", apstrLogName, apblnConst_DebugMode)

    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintOtherPatternCnt = 0
        Erase aptblOtherPatternTable
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGet_OtherPatternInfo = true
    
End Function

Sub asSet_DateInformation()
'************************************************************************
'*  関数名      : Sub asSet_DateInformation
'*  機能概要    : 日付情報の取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    '別パターンの開始日
    If apintOtherPatternCnt <> 0 Then
        apstrOtherPatternStartDate = aptblOtherPatternTable(IDX_OTHER_PATTERN_START_DATE, 0)
    End If
    
    '当該パターンの開始日の前日
    if apstrUseDate = "0000/00/00" then
        apstrYesterday = "0000/00/00"
    else
        apstrYesterday = DateAdd("d", -1, apstrUseDate)
    end if

End Sub

Function afCheck_DateDuplicate()
'************************************************************************
'*  関数名      : Function afCheck_DateDuplicate
'*  機能概要    : 別パターンと日付重複の確認
'*  引数        : 無し
'*  戻り値      : true        重複なし
'*              : false       重複あり
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afCheck_DateDuplicate = false

    '別パターンの開始日と比較
    If apstrOtherPatternStartDate = apstrUseDate Then
        Call csOutputLogDebug("afCheck_DateDuplicate(descriptionAjax_insert.asp)", "日付重複：今回登録日：" & apstrUseDate & "、別パターン開始日：" & apstrOtherPatternStartDate, apblnConst_DebugMode)
        Exit function
    End If

    afCheck_DateDuplicate = true

End Function

Function afMain_Insert()
'************************************************************************
'*  関数名      : Function afMain_Insert()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Dim xIdx

    afMain_Insert = False
    
    '--------------------------------------------------------
    ' 実テーブルへの登録
    '--------------------------------------------------------
    'DELETE
    If Not afDeleteTable() Then
        Exit Function
    End If

    'INSERT
    apInsertTotal = 0
    For xIdx = 0 to P_CON_MAX_AT_PATTERN - 1
        If Not afInsertTable(xIdx) Then
            Exit Function
        End If
        
        apInsertTotal = apInsertTotal + apRcdCount
    Next 

    '別パターンの使用終了日更新
    If apInsertTotal <> 0 Then
        If Not afUpdateEndDate_OtherPattern()  Then
            Exit Function
        End If
    End If


    afMain_Insert = True
    
End Function

Function afUpdateEndDate_OtherPattern()
'************************************************************************
'*  関数名      : Function afUpdateEndDate_OtherPattern
'*  機能概要    : 別パターンの終了日更新
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateEndDate_OtherPattern = false

    If apintOtherPatternCnt = 0 Then
        Call csOutputLogDebug("MAIN(descriptionAjax_insert.asp)", "更新対象データ無し（別パターン登録なし）", apblnConst_DebugMode)
        afUpdateEndDate_OtherPattern  = true
        Exit function
    End If
    
    '別パターンの開始日と比較
    If apstrOtherPatternStartDate >= apstrUseDate Then
        Call csOutputLogDebug("MAIN(descriptionAjax_insert.asp)", "日付の大小により、別パターンデータ更新の必要なし：今回登録日：" & apstrUseDate & "、別パターン開始日：" & apstrOtherPatternStartDate, apblnConst_DebugMode)
        afUpdateEndDate_OtherPattern  = true
        Exit function
    End If

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql + " UPDATE M_営業日報_明細設定 "
    xSql = xSql + " SET "
    xSql = xSql + "   ﾊﾟﾀｰﾝ使用終了日 = ? "
    xSql = xSql + "   , 更新ﾕｰｻﾞ企業CD = ? "
    xSql = xSql + "   , ﾕｰｻﾞID = ? "
    xSql = xSql + "   , 更新日付 = ? "
    xSql = xSql + " WHERE "
    xSql = xSql + "       企業CD = ? "
    xSql = xSql + "   AND 業態CD = ? "
    xSql = xSql + "   AND 店舗CD = ? "
    xSql = xSql + "   AND ﾊﾟﾀｰﾝCD = ? "

    'パラメタ設定
    '更新内容
    Call xParameterList.AddVarchar(apstrYesterday, 10)             'ﾊﾟﾀｰﾝ使用終了日, varchar(10)
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)      '企業コード, numeric(8, 0)
    Call xParameterList.AddVarchar(Session("LogonID"), 8)          'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)        '作成日時, varchar(19)

    '条件
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)      '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apintGyotaiCD, 4, 0)            '業態コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)             '店舗コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apPatternOther, 1, 0)           'ﾊﾟﾀｰﾝCD, numeric(1, 0)
    
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateEndDate_OtherPattern(descriptionAjax_insert.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing

    afUpdateEndDate_OtherPattern = true
    
End Function

Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : 実テーブルへのINSERT前のDELETE
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xRcdCount

    afDeleteTable = false

    Set xParameterList = New ParameterList
    
    'まずDELETE
    xSql = ""
    xSql = xSql + " DELETE FROM M_営業日報_明細設定 "
    xSql = xSql + " WHERE "
    xSql = xSql + " 企業CD = ? "
    xSql = xSql + " AND 業態CD = ? "
    xSql = xSql + " AND 店舗CD = ? "
    xSql = xSql + " AND ﾊﾟﾀｰﾝCD = ? "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintGyotaiCD, 4, 0)         '業態CD
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD
    Call xParameterList.AddNumeric(apPatternMy, 1, 0)          '店舗CD

    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateEndDate_OtherPattern(descriptionAjax_insert.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing

    afDeleteTable = true
    
End Function

Function afInsertTable(vIdx)
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Dim xstrUseStartDay
    Dim xstrUseEndDay
    Dim xintMeisaiID
    Dim xintFreeFlg
    Dim xintMenuGroup
    Dim xintMenuBumon
    Dim xstrMenuCode
    Dim xstrMeisaiName
    Dim xstrUnit
    Dim xintOrder
    Dim xstrDisplayStartDay
    Dim xstrDisplayEndDay
    Dim xBunrui
    Dim xCntMenuGroup
    Dim xCntMenuBumon
    
    afInsertTable = False

    xBunrui = apRequestDataMap.GetInt("idSelectBunrui_" & vIdx , 0) 
    xCntMenuGroup = apRequestDataMap.GetInt("hidCntMenuGroup", 0) 
    xCntMenuBumon = apRequestDataMap.GetInt("hidCntMenuBumon", 0) 
    
    '各項目を画面から取得
    '開始日：画面設定項目より取得
    xstrUseStartDay = apstrUseDate
    
    '終了日：別パターンの開始日との大小により、最大値かまたは別パターンの開始前日
    xstrUseEndDay   = "9999/99/99"
    If apintOtherPatternCnt <> 0 Then
        If aptblOtherPatternTable(IDX_OTHER_PATTERN_START_DATE, 0) > xstrUseStartDay Then
            xstrUseEndDay = DateAdd("d", -1, aptblOtherPatternTable(IDX_OTHER_PATTERN_START_DATE, 0))
        End If
    End If
    
    '明細連番はINDEXそのまま
    xintMeisaiID    = vIdx + 1
    
    '自由設定だったら「１」設定（メニューグループ、部門無し時も「1」設定）
    xintFreeFlg     = 0
    If cInt(xBunrui) = cInt(aparrSelectBunruiID(4)) Or (xCntMenuGroup = 0 And xCntMenuBumon = 0) Then
        Call csOutputLogDebug("afInsertTable(descriptionAjax_insert.asp)", "値設定開始：自由設定フラグ／１", apblnConst_DebugMode)
        xintFreeFlg     = 1
    End If

    'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
    xintMenuGroup = 0
    If cInt(xBunrui) = cInt(aparrSelectBunruiID(1)) Then
        xintMenuGroup   = apRequestDataMap.GetInt("idSelectMenuGroup_" & vIdx, 0)
    End If
    
    'ﾒﾆｭｰ部門
    xintMenuBumon = 0
    If cInt(xBunrui) = cInt(aparrSelectBunruiID(2)) Then
        xintMenuBumon   = apRequestDataMap.GetInt("idSelectMenuBumon_" & vIdx, 0)
    End If
    
    'ﾒﾆｭｰ直接指定
    xstrMenuCode = ""
    If cInt(xBunrui) = cInt(aparrSelectBunruiID(3)) Then
        xstrMenuCode    = apRequestDataMap.GetStr("idTextMenuCode_" & vIdx)
    End If
    
    '明細項目名称
    xstrMeisaiName  = ""
    If cInt(xBunrui) = cInt(aparrSelectBunruiID(4)) Or (xCntMenuGroup = 0 And xCntMenuBumon = 0) Then
        xstrMeisaiName  = apRequestDataMap.GetStr("idTextDirect_" & vIdx)
    End If
    
    '単位はそのまま
    xstrUnit        = apRequestDataMap.GetStrNullToDefault("idTextUnit_" & vIdx, "")
    
    '表示順もそのまま
    xintOrder       = apRequestDataMap.GetInt("idTextOrderby_" & vIdx, 99)
    
    xstrDisplayStartDay = apRequestDataMap.GetStrNullToDefault("idDisplayFrom_" & vIdx, "0000/00/00")
    xstrDisplayEndDay   = apRequestDataMap.GetStrNullToDefault("idDisplayTo_" & vIdx, "9999/99/99")
    
    'INSERT実施チェック
    If xIntMenuGroup = 0 And xintMenuBumon = 0 And xstrMenuCode = "" And xstrMeisaiName = "" Then
        Call csOutputLogDebug("afInsertTable(descriptionAjax_insert.asp)", "登録データ無しのためINSERTスキップ", apblnConst_DebugMode)
        afInsertTable = True
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    
    'INSERT
    xParameterList.Clear()
    xSql = ""
    xSql = xSql + " INSERT INTO M_営業日報_明細設定  "
    xSql = xSql + " ( "
    xSql = xSql + "     企業CD "
    xSql = xSql + "   , 業態CD "
    xSql = xSql + "   , 店舗CD "
    xSql = xSql + "   , ﾊﾟﾀｰﾝCD "
    xSql = xSql + "   , ﾊﾟﾀｰﾝ使用開始日 "
    xSql = xSql + "   , ﾊﾟﾀｰﾝ使用終了日 "
    xSql = xSql + "   , 明細項目ID "
    xSql = xSql + "   , 自由設定項目ﾌﾗｸﾞ "
    xSql = xSql + "   , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql + "   , ﾒﾆｭｰ部門CD "
    xSql = xSql + "   , ﾒﾆｭｰCD "
    xSql = xSql + "   , 明細項目名称 "
    xSql = xSql + "   , 単位名称 "
    xSql = xSql + "   , 表示順 "
    xSql = xSql + "   , 表示期間開始日 "
    xSql = xSql + "   , 表示期間終了日 "
    xSql = xSql + "   , 更新ﾕｰｻﾞ企業CD "
    xSql = xSql + "   , ﾕｰｻﾞID "
    xSql = xSql + "   , 更新日付 "
    xSql = xSql + " ) "
    xSql = xSql + " VALUES "
    xSql = xSql + " ( "
    xSql = xSql + "     ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + "   , ? "
    xSql = xSql + " ) "
    
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintGyotaiCD, 4, 0)         '業態CD
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD
    Call xParameterList.AddNumeric(apPatternMy, 1, 0)           'ﾊﾟﾀｰﾝCD
    Call xParameterList.AddVarchar(xstrUseStartDay, 10)         'ﾊﾟﾀｰﾝ使用開始日
    Call xParameterList.AddVarchar(xstrUseEndDay, 10)           'ﾊﾟﾀｰﾝ使用終了日
    Call xParameterList.AddNumeric(xintMeisaiID, 2, 0)          '明細項目ID
    Call xParameterList.AddVarchar(xintFreeFlg, 1)              '自由設定項目ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(xintMenuGroup, 4, 0)         'ﾒﾆｭｰｸﾞﾙｰﾌﾟID
    Call xParameterList.AddNumeric(xintMenuBumon, 4, 0)         'ﾒﾆｭｰ部門ID
    Call xParameterList.AddVarchar(xstrMenuCode, 20)            'ﾒﾆｭｰCD
    Call xParameterList.AddVarchar(xstrMeisaiName, 50)          '明細項目名称
    Call xParameterList.AddVarchar(xstrUnit, 8)                 '単位名称
    Call xParameterList.AddNumeric(xintOrder, 2, 0)             '表示順
    Call xParameterList.AddVarchar(xstrDisplayStartDay, 10)     '表示期間開始日
    Call xParameterList.AddVarchar(xstrDisplayEndDay, 10)       '表示期間終了日

    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業コード, numeric(8, 0)
    Call xParameterList.AddVarchar(Session("LogonID"), 8)       'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    
    If Not cfExecSql_Param(xSql, xParameterList, apRcdCount, "afInsertTable(descriptionAjax_insert.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,apRcdCount)
    Set xParameterList = Nothing
    
    afInsertTable = True
    
End Function







Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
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
}
<%
End Sub
%>

