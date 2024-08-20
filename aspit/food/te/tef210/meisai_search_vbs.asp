<!-- meisai_search_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_search_vbs.asp
'*  機能概要    : 検索処理で使用するVBScriptのaspファイル
'*  備考        : meisai_vbs.asp、meisai_ajax_search.asp、meisai_ajax_sync.asp
'*              : で使用される
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*              : Rev 21.10.6  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 松尾
'*              : Rev 23.4.6  V2A9-616 期間シフト入力の社員シフト人件費修正対応(help-9199) by 末永
'*              : Rev 24.8.20  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************


Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : 明細検索の主処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
    Dim xdateCopyBaseFrom
    Dim xdateCopyBaseTo
    
    Call csOutputLogDebug("asMain_MeisaiSearch(meisai_search_vbs.asp)", "BEGIN", apblnConst_DebugMode)
    Call csMonitorLog("meisai_search_vbs.asp", "asMain_MeisaiSearch:BEGIN")
    
    '--------------------------------------------------------
    ' 変数の準備
    '--------------------------------------------------------
    apintResultCode = G_CON_RESULT_CODE_NG
    apintPatternCnt = 0
    apintTimeZoneCnt = 0
    apintJugyoinCnt = 0
    apintMaxCellHeight = 31
    apintTotalCellHeight = 31
    If apblnIsTenpo Then
        apintTenpoCd = apintLogonTenpoCd
    Else
        '--------------------------------------------------------
        ' 店舗INDEX→店舗CD
        '--------------------------------------------------------
        Call csMonitorLog("meisai_search_vbs.asp", "cfGetTenpoCd_Param")
        apintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyo, apintTenpo, apblnConst_DebugMode)
        Call csOutputLogDebug("asMain_MeisaiSearch(meisai_search_vbs.asp)", "apintTenpoCd=" & apintTenpoCd, apblnConst_DebugMode)
    End If
    If apintPageMove > 0 Then
        If Not(afGetKintaiKihon(aplngKigyo, apintTenpoCd)) Then
            apintDefault_ErrCd = 3
            apintResultCode = G_CON_RESULT_CODE_NG
            Exit Sub
        End If
    End If
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY Then
        If apintTargetKikanKubun = P_CON_KIKAN_KUBUN_GATSUDO Then
            '月度指定・複写作成
            xdateCopyBaseFrom = apdateCopyBaseDate
            If apintJugyoinKubun = P_CON_JUGYOIN_KUBUN_PA Then
                Call csGetGetudoDate(apdateCopyToGatsudo, apintShimeDay_PA, apintGatsudoFlg_PA, apdateTargetKikanFrom, apdateTargetKikanTo)
            Else
                Call csGetGetudoDate(apdateCopyToGatsudo, apintShimeDay, apintGatsudoFlg, apdateTargetKikanFrom, apdateTargetKikanTo)
            End If
            apintTargetDays = DateDiff("d", apdateTargetKikanFrom, apdateTargetKikanTo) + 1
            Call csOutputLogDebug("asMain_MeisaiSearch(meisai_search_vbs.asp)", "月度指定・複写作成：" & xdateCopyBaseFrom & "→(" & apdateTargetKikanFrom & "～" & apdateTargetKikanTo & "(" & apintTargetDays & "日))", apblnConst_DebugMode)
        Else
            '期間指定・複写作成
            xdateCopyBaseFrom = apdateCopyBaseDate
            apdateTargetKikanFrom   = apdateCopyToDate
            apdateTargetKikanTo     = cfFormatDateYMD(DateAdd("d", (apintTargetDays - 1), apdateTargetKikanFrom))
            Call csOutputLogDebug("asMain_MeisaiSearch(meisai_search_vbs.asp)", "期間指定・複写作成：" & xdateCopyBaseFrom & "→(" & apdateTargetKikanFrom & "～" & apdateTargetKikanTo & "(" & apintTargetDays & "日))", apblnConst_DebugMode)
        End If
    Else
        If apintTargetKikanKubun = P_CON_KIKAN_KUBUN_GATSUDO Then
            '月度指定・通常作成
            If apintJugyoinKubun = P_CON_JUGYOIN_KUBUN_PA Then
                Call csGetGetudoDate(apdateTargetGatsudo, apintShimeDay_PA, apintGatsudoFlg_PA, apdateTargetKikanFrom, apdateTargetKikanTo)
            Else
                Call csGetGetudoDate(apdateTargetGatsudo, apintShimeDay, apintGatsudoFlg, apdateTargetKikanFrom, apdateTargetKikanTo)
            End If
            apintTargetDays = DateDiff("d", apdateTargetKikanFrom, apdateTargetKikanTo) + 1
            Call csOutputLogDebug("asMain_MeisaiSearch(meisai_search_vbs.asp)", "月度指定・通常作成：(" & apdateTargetKikanFrom & "～" & apdateTargetKikanTo & "(" & apintTargetDays & "日))", apblnConst_DebugMode)
        Else
            '期間指定・通常作成
            apdateTargetKikanFrom   = apdateTargetDate
            apdateTargetKikanTo     = cfFormatDateYMD(DateAdd("d", (apintTargetDays - 1), apdateTargetKikanFrom))
            Call csOutputLogDebug("asMain_MeisaiSearch(meisai_search_vbs.asp)", "期間指定・通常作成：(" & apdateTargetKikanFrom & "～" & apdateTargetKikanTo & "(" & apintTargetDays & "日))", apblnConst_DebugMode)
        End If
    End If
    
    apblnEnableLinkTEF060 = cfCheckUseFunction_t("tef060", False)
    If apintPageMove = 1 Then
        apblnEnableLinkTEF060 = False
    End If
    
    '--------------------------------------------------------
    ' [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の事前削除
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afDeleteWork")
    If Not afDeleteWork() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 従業員リストを構築
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afInsertWork_JugyoinList")
    If Not afInsertWork_JugyoinList() Then
        Exit Sub
    End If
    If apintExecKubun = P_CON_EXEC_KUBUN_REFER Then
        '従業員シフト設定リストを構築
        If Not afInsertWork_JugyoinShiftSetting() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' シフトパターンデータリストを構築
    '--------------------------------------------------------
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY Then
        xdateCopyBaseTo = cfFormatDateYMD(DateAdd("d", (apintTargetDays - 1), xdateCopyBaseFrom))
        '複写元データを作成
        Call csMonitorLog("meisai_search_vbs.asp", "afInsertWork_ShiftPatternDataList(複写元)")
        If Not afInsertWork_ShiftPatternDataList(xdateCopyBaseFrom, xdateCopyBaseTo) Then
            Exit Sub
        End If
        '複写先データを作成
        Call csMonitorLog("meisai_search_vbs.asp", "afInsertWork_ShiftPatternCopyDataList(複写先)")
        If Not afInsertWork_ShiftPatternCopyDataList(apdateTargetKikanFrom, apdateTargetKikanTo, DateDiff("d", apdateTargetKikanFrom, xdateCopyBaseFrom)) Then
            Exit Sub
        End If
    Else
        '複写でなく通常
        Call csMonitorLog("meisai_search_vbs.asp", "afInsertWork_ShiftPatternDataList")
        If Not afInsertWork_ShiftPatternDataList(apdateTargetKikanFrom, apdateTargetKikanTo) Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' パターンCDを更新（※表示制御区分=1のパターンCDを0クリア）
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afUpdateWork_PatternCode")
    If Not afUpdateWork_PatternCode() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 人件費計算（※必要最低限）
    '--------------------------------------------------------
    If apblnShowTotalInfo Then
        Call csMonitorLog("meisai_search_vbs.asp", "afUpdateWork_TargetFlag")
        If Not afUpdateWork_TargetFlag() Then
            Exit Sub
        End If
        Call csMonitorLog("meisai_search_vbs.asp", "afSelectExistWork_TargetFlag")
        Select Case afSelectExistWork_TargetFlag()
        Case SQL_NG
            Exit Sub
        Case SQL_DATA_NONE
        Case Else
            Call csMonitorLog("meisai_search_vbs.asp", "afUpdateWork_CaluculateJinkenhi")
            If Not afUpdateWork_CaluculateJinkenhi(0, apdateTargetKikanFrom, apdateTargetKikanTo) Then
                Exit Sub
            End If
        End Select
    Else
        '労働時間を更新（※申請データ分）
        Call csMonitorLog("meisai_search_vbs.asp", "afUpdateWork_ApplyDataWorkTime")
        If Not afUpdateWork_ApplyDataWorkTime() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 表示順を更新（※従業員単位で設定）
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afUpdateWork_SortOrder")
    If Not afUpdateWork_SortOrder() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_人員配置F]の初期登録
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afDelete_WE_JininHaichiF")
    If Not afDelete_WE_JininHaichiF(0, 0, "", "") Then
        Exit Sub
    End If
    Call csMonitorLog("meisai_search_vbs.asp", "afInsert_WE_JininHaichiF")
    If Not afInsert_WE_JininHaichiF(0, 0, "", "") Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_勤怠F]の初期登録
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afDelete_WE_KintaiF")
    If Not afDelete_WE_KintaiF(0, 0, "", "") Then
        Exit Sub
    End If
    Call csMonitorLog("meisai_search_vbs.asp", "afInsert_WE_KintaiF")
    If Not afInsert_WE_KintaiF(0, 0, "", "") Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_月給人件費F]の初期登録
    '--------------------------------------------------------
    If apblnShowTotalInfo Then
        Call csMonitorLog("meisai_search_vbs.asp", "afDelete_WE_GekkyuJinkenhiF")
        If Not afDelete_WE_GekkyuJinkenhiF() Then
            Exit Sub
        End If
        Call csMonitorLog("meisai_search_vbs.asp", "afInsert_WE_GekkyuJinkenhiF")
        If Not afInsert_WE_GekkyuJinkenhiF() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' パターンリストを取得（表の左上ヘッダ部・セレクトボックスなどで使用）
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afGetPatternList")
    If Not afGetPatternList(apintPatternCnt, aparrPatternTbl) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 時間帯リストを取得（表の左上ヘッダ部で使用）
    '--------------------------------------------------------
    If apintInputMethod = P_CON_INPUT_METHOD_TIME_HHMM Then
        Call csMonitorLog("meisai_search_vbs.asp", "afGetTimeZoneList")
        If Not afGetTimeZoneList(apintTimeZoneCnt, aparrTimeZoneTbl) Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 年月日データリストを取得（表の右上ヘッダ部で使用）
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afGetDateList")
    If Not afGetDateList(apintDateCnt, aparrDateTbl) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 従業員表示項目リストを取得（表の左下データ部で使用）
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afGetJugyoinColumnList")
    If Not afGetJugyoinColumnList(aparrJugyoinColumnCnt, aparrJugyoinColumnTbl) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 従業員データリストを取得（表の左下データ部で使用）
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afGetJugyoinList")
    If Not afGetJugyoinList(apintJugyoinCnt, aparrJugyoinTbl) Then
        Exit Sub
    End If
    'セル高さ最大値とセル高さ合計を算出
    Call asCaluculateCellHeight()
    
    '--------------------------------------------------------
    ' シフトパターンデータリストを取得（表の右下データ部で使用）
    '--------------------------------------------------------
    Call csMonitorLog("meisai_search_vbs.asp", "afGetShiftPatternDataList")
    'シフトパターン基本データリスト取得（日付単位データ・勤務時間なし）
    If Not afGetShiftBaseDataList() Then
        Exit Sub
    End If
    'シフト入力データリスト取得（レイヤ表示用の詳細データ・従業員単位労働時間の集計）
    If Not afGetShiftInputDataList() Then
        Exit Sub
    End If
    'シフト申請データリスト取得（レイヤ表示用の詳細データ）
    If Not afGetShiftApplyDataList() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 複写元合計シフト人数のカウントリストを取得（表の右上データ部で使用）
    '--------------------------------------------------------
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY Then
        If Not afGetCountShiftCopyBaseList(xdateCopyBaseFrom, xdateCopyBaseTo) Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 必要合計人数リスト取得処理（表の右上データ部で使用）
    '--------------------------------------------------------
    If apblnShowRequiredNumber Then
        If Not afGetRequiredNumberList() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 総計情報取得処理
    '--------------------------------------------------------
    If apblnShowTotalInfo Then
        If Not afGetTotalInfo() Then
            Exit Sub
        End If
    End If
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    If err<>0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(Err.Number, "asMain_MeisaiSearch(meisai_search_vbs.asp):" & Err.Description, "Error", apstrLogName)
    Else
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("期間シフト入力")
    End If
    
    Call csMonitorLog("meisai_search_vbs.asp", "asMain_MeisaiSearch:END")
    Call csOutputLogDebug("asMain_MeisaiSearch(meisai_search_vbs.asp)", "END", apblnConst_DebugMode)
    
End Sub


'******
'*----- [WE_ｼﾌﾄﾃﾞｰﾀ更新F]のメンテナンス関数群
'******

Function afDeleteWork()
'************************************************************************
'*  関数名      : Function afDeleteWork
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の事前削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteWork = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork = True
    
End Function


Function afInsertWork_JugyoinList()
'************************************************************************
'*  関数名      : Function afInsertWork_JugyoinList
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]に従業員リストを構築する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]が"9999/99/99"固定
'*              : [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[ｼﾌﾄ順]が0固定
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.9.03  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim x18YearsAgo
    
    afInsertWork_JugyoinList = False
    
    x18YearsAgo = cfFormatDateYMD(DateAdd("yyyy", -18, apdateTargetKikanFrom))
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ順]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[所属店舗CD]"
    xSql = xSql & ",[所属部署CD]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾗﾝｸ]"
    xSql = xSql & ",[評価]"
    xSql = xSql & ",[管理区分名称1]"
    xSql = xSql & ",[管理区分名称2]"
    xSql = xSql & ",[管理区分名称3]"
    xSql = xSql & ",[対象ﾌﾗｸﾞ]"
    xSql = xSql & ",[表示用社員CD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [作成日時]"
    xSql = xSql & ",? AS [SESSIONID]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    xSql = xSql & ",[M_社員].[企業CD]"
    xSql = xSql & ",[M_社員].[社員CD]"
    xSql = xSql & ",'9999/99/99' AS [年月日]"
    xSql = xSql & ",0 AS [ｼﾌﾄ順]"
    xSql = xSql & ",? AS [店舗CD]"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & ",? AS [部署CD]"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
    Else
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS [部署CD]"
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '新店舗開始日:Varchar(10)
    End If
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS [所属店舗CD]"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '新店舗開始日:Varchar(10)
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS [所属部署CD]"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '新店舗開始日:Varchar(10)
    xSql = xSql & ",[M_社員].[社員区分]"
    xSql = xSql & ",[M_社員].[氏名]"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN ISNULL([M_社員].[生年月日], '9999/99/99') = '9999/99/99' THEN 0"
    xSql = xSql & " WHEN [M_社員].[生年月日] > ? THEN 1"
    xSql = xSql & " ELSE 2"
    xSql = xSql & " END AS 生年月日ﾌﾗｸﾞ"
    Call xParameterList.AddVarchar(x18YearsAgo, 10)                 '生年月日:Varchar(10)
    xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
    xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
    xSql = xSql & ",ISNULL(管理区分1.[管理区分名称], '') AS 管理区分名称1"
    xSql = xSql & ",ISNULL(管理区分2.[管理区分名称], '') AS 管理区分名称2"
    xSql = xSql & ",ISNULL(管理区分3.[管理区分名称], '') AS 管理区分名称3"
    xSql = xSql & ",0 AS 対象ﾌﾗｸﾞ"
    xSql = xSql & ",[M_社員].[表示用社員CD]"
    xSql = xSql & " FROM [M_社員] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_管理区分] AS 管理区分1 WITH(NOLOCK)"
    xSql = xSql & " ON 管理区分1.[企業CD] = [M_社員].[企業CD]"
    xSql = xSql & " AND 管理区分1.[管理区分CD] = [M_社員].[管理区分]"
    xSql = xSql & " LEFT JOIN [M_管理区分] AS 管理区分2 WITH(NOLOCK)"
    xSql = xSql & " ON 管理区分2.[企業CD] = [M_社員].[企業CD]"
    xSql = xSql & " AND 管理区分2.[管理区分CD] = [M_社員].[管理区分2]"
    xSql = xSql & " LEFT JOIN [M_管理区分] AS 管理区分3 WITH(NOLOCK)"
    xSql = xSql & " ON 管理区分3.[企業CD] = [M_社員].[企業CD]"
    xSql = xSql & " AND 管理区分3.[管理区分CD] = [M_社員].[管理区分3]"

    xSql = xSql & " WHERE [M_社員].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [M_社員].[入社年月日] <= ?"
    Call xParameterList.AddVarchar(cfFormatDateYMD(apdateTargetKikanTo), 10)     '入社年月日:Varchar(10)
    xSql = xSql & " AND [M_社員].[退社年月日] >= ?"
    Call xParameterList.AddVarchar(cfFormatDateYMD(apdateTargetKikanFrom), 10)   '退社年月日:Varchar(10)
    If apstrJugyoinCd <> "" Then    '条件：従業員CD
        xSql = xSql & " AND [M_社員].[表示用社員CD] = ?"
        Call xParameterList.AddNumeric(apstrJugyoinCd, 8, 0)        '表示用社員CD:Numeric(8, 0)
    End If
    Select Case apintJugyoinKubun   '条件：従業員区分
    Case P_CON_JUGYOIN_KUBUN_SHAIN
        xSql = xSql & " AND [M_社員].[社員区分] = 0"
    Case P_CON_JUGYOIN_KUBUN_PA
        xSql = xSql & " AND [M_社員].[社員区分] IN (1, 2)"
    End Select
    Select Case apintAgeKubun       '条件：年齢
    Case P_CON_AGE_KUBUN_UNDER_18
        xSql = xSql & " AND [M_社員].[生年月日] > ?"
        xSql = xSql & " AND [M_社員].[生年月日] < '9999/99/99'"
        Call xParameterList.AddVarchar(x18YearsAgo, 10)             '生年月日:Varchar(10)
    Case P_CON_AGE_KUBUN_18_OR_OLDER
        xSql = xSql & " AND [M_社員].[生年月日] <= ?"
        Call xParameterList.AddVarchar(x18YearsAgo, 10)             '生年月日:Varchar(10)
    End Select
    If apintKanrikubun1 > 0 Then    '条件：管理区分
        xSql = xSql & " AND ([M_社員].[管理区分] = ? OR [M_社員].[管理区分2] = ? OR [M_社員].[管理区分3] = ?)"
        Call xParameterList.AddNumeric(apintKanrikubun1, 2, 0)            '管理区分:Numeric(2, 0)
        Call xParameterList.AddNumeric(apintKanrikubun1, 2, 0)            '管理区分2:Numeric(2, 0)
        Call xParameterList.AddNumeric(apintKanrikubun1, 2, 0)            '管理区分3:Numeric(2, 0)
    End If
    If apintKanrikubun2 > 0 Then
        xSql = xSql & " AND ([M_社員].[管理区分] = ? OR [M_社員].[管理区分2] = ? OR [M_社員].[管理区分3] = ?)"
        Call xParameterList.AddNumeric(apintKanrikubun2, 2, 0)            '管理区分:Numeric(2, 0)
        Call xParameterList.AddNumeric(apintKanrikubun2, 2, 0)            '管理区分2:Numeric(2, 0)
        Call xParameterList.AddNumeric(apintKanrikubun2, 2, 0)            '管理区分3:Numeric(2, 0)
    End If
    If apintKanrikubun3 > 0 Then
        xSql = xSql & " AND ([M_社員].[管理区分] = ? OR [M_社員].[管理区分2] = ? OR [M_社員].[管理区分3] = ?)"
        Call xParameterList.AddNumeric(apintKanrikubun3, 2, 0)            '管理区分:Numeric(2, 0)
        Call xParameterList.AddNumeric(apintKanrikubun3, 2, 0)            '管理区分2:Numeric(2, 0)
        Call xParameterList.AddNumeric(apintKanrikubun3, 2, 0)            '管理区分3:Numeric(2, 0)
    End If
    xSql = xSql & " AND ("
    '自所属社員は表示'
    xSql = xSql & " (CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END = ?"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)       '新店舗開始日:Varchar(10)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND"
        xSql = xSql & " CASE WHEN [M_社員].[新店舗開始日] <= ? THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END = ?"
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '新店舗開始日:Varchar(10)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    'すでにシフト組されている従業員も表示（応援の追加）'
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [E_人員配置F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [E_人員配置F].[企業CD] = [M_社員].[企業CD]"
    xSql = xSql & " AND [E_人員配置F].[社員CD] = [M_社員].[社員CD]"
    xSql = xSql & " AND [E_人員配置F].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & " AND [E_人員配置F].[店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND [E_人員配置F].[部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [E_人員配置F].[勤務区分] <> 2"
    xSql = xSql & ")"
    '申請がある従業員も表示（応援の追加）'
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [E_ｼﾌﾄ申請F].[企業CD] = [M_社員].[企業CD]"
    xSql = xSql & " AND [E_ｼﾌﾄ申請F].[社員CD] = [M_社員].[社員CD]"
    xSql = xSql & " AND [E_ｼﾌﾄ申請F].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & " AND [E_ｼﾌﾄ申請F].[店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND [E_ｼﾌﾄ申請F].[部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [E_ｼﾌﾄ申請F].[勤務区分] <> 2"
    xSql = xSql & ")"
    xSql = xSql & ")"

    Call csSQLMonitorLog("meisai_search_vbs.asp", "afInsertWork_JugyoinList", xSql, xParameterList)

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_JugyoinList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
       apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertWork_JugyoinList = True
    
End Function


Function afInsertWork_JugyoinShiftSetting()
'************************************************************************
'*  関数名      : Function afInsertWork_JugyoinShiftSetting
'*  機能概要    : [WE_従業員シフト設定]に従業員シフト設定リストを構築する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 「シフトを作成する（申請/予定をセット）」用
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xWeekKubun  '曜日区分：0～6(日曜～土曜)、7(祝祭)
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsertWork_JugyoinShiftSetting = False
    
    Set xParameterList = New ParameterList
    For xWeekKubun = 0 To 7
        xParameterList.Clear()
        'SQL文
        xSql = ""
        xSql = xSql & "INSERT INTO [WE_従業員シフト設定] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[社員CD]"
        xSql = xSql & ",[曜日区分]"
        xSql = xSql & ",[ｼﾌﾄ順]"
        xSql = xSql & ",[勤務区分]"
        xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[出勤時間]"
        xSql = xSql & ",[退勤時間]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " 社員情報.[SESSIONID]"
        xSql = xSql & ",社員情報.[作成日時]"
        xSql = xSql & ",社員情報.[サーバー名]"
        xSql = xSql & ",[M_社員].[企業CD]"
        xSql = xSql & ",[M_社員].[社員CD]"
        xSql = xSql & ",? AS [曜日区分]"
        Call xParameterList.AddNumeric(xWeekKubun, 1, 0)    '曜日区分:Numeric(1, 0)
        xSql = xSql & ",1 AS [ｼﾌﾄ順]"
        xSql = xSql & ",CASE [M_社員].[出勤区分" & xWeekKubun & "] WHEN 0 THEN 0 WHEN 1 THEN 2 END AS [勤務区分]"
        xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] AS [ｼﾌﾄﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[M_社員].[出勤時間開始" & xWeekKubun & "] AS [出勤時間]"
        xSql = xSql & ",CASE WHEN ISNULL([M_社員].[出勤時間開始" & xWeekKubun & "], '') <> '' AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "], '') <> ''"
        xSql = xSql & " THEN [M_社員].[休憩開始時間" & xWeekKubun & "]"
        xSql = xSql & " ELSE [M_社員].[出勤時間終了" & xWeekKubun & "]"
        xSql = xSql & " END AS [退勤時間]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
        xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
        xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
        xSql = xSql & " AND 社員情報.[サーバー名] = ?"
        xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
        xSql = xSql & " AND [M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] >= 0"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " 社員情報.[SESSIONID]"
        xSql = xSql & ",社員情報.[作成日時]"
        xSql = xSql & ",社員情報.[サーバー名]"
        xSql = xSql & ",[M_社員].[企業CD]"
        xSql = xSql & ",[M_社員].[社員CD]"
        xSql = xSql & ",? AS [曜日区分]"
        Call xParameterList.AddNumeric(xWeekKubun, 1, 0)    '曜日区分:Numeric(1, 0)
        xSql = xSql & ",2 AS [ｼﾌﾄ順]"
        xSql = xSql & ",CASE [M_社員].[出勤区分" & xWeekKubun & "] WHEN 0 THEN 0 WHEN 1 THEN 2 END AS [勤務区分]"
        xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] AS [ｼﾌﾄﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[M_社員].[休憩終了時間" & xWeekKubun & "] AS [出勤時間]"
        xSql = xSql & ",CASE WHEN ISNULL([M_社員].[休憩終了時間" & xWeekKubun & "], '') <> '' AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "_2], '') <> ''"
        xSql = xSql & " THEN [M_社員].[休憩開始時間" & xWeekKubun & "_2]"
        xSql = xSql & " ELSE [M_社員].[出勤時間終了" & xWeekKubun & "]"
        xSql = xSql & " END AS [退勤時間]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
        xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
        xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
        xSql = xSql & " AND 社員情報.[サーバー名] = ?"
        xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
        xSql = xSql & " AND ISNULL([M_社員].[出勤時間開始" & xWeekKubun & "], '') <> ''"
        xSql = xSql & " AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "], '') <> ''"
        xSql = xSql & " AND [M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] >= 0"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " 社員情報.[SESSIONID]"
        xSql = xSql & ",社員情報.[作成日時]"
        xSql = xSql & ",社員情報.[サーバー名]"
        xSql = xSql & ",[M_社員].[企業CD]"
        xSql = xSql & ",[M_社員].[社員CD]"
        xSql = xSql & ",? AS [曜日区分]"
        Call xParameterList.AddNumeric(xWeekKubun, 1, 0)    '曜日区分:Numeric(1, 0)
        xSql = xSql & ",3 AS [ｼﾌﾄ順]"
        xSql = xSql & ",CASE [M_社員].[出勤区分" & xWeekKubun & "] WHEN 0 THEN 0 WHEN 1 THEN 2 END AS [勤務区分]"
        xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] AS [ｼﾌﾄﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[M_社員].[休憩終了時間" & xWeekKubun & "_2] AS [出勤時間]"
        xSql = xSql & ",CASE WHEN ISNULL([M_社員].[休憩終了時間" & xWeekKubun & "_2], '') <> '' AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "_3], '') <> ''"
        xSql = xSql & " THEN [M_社員].[休憩開始時間" & xWeekKubun & "_3]"
        xSql = xSql & " ELSE [M_社員].[出勤時間終了" & xWeekKubun & "]"
        xSql = xSql & " END AS [退勤時間]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
        xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
        xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
        xSql = xSql & " AND 社員情報.[サーバー名] = ?"
        xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
        xSql = xSql & " AND ISNULL([M_社員].[出勤時間開始" & xWeekKubun & "], '') <> ''"
        xSql = xSql & " AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "], '') <> ''"
        xSql = xSql & " AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "_2], '') <> ''"
        xSql = xSql & " AND [M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] >= 0"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " 社員情報.[SESSIONID]"
        xSql = xSql & ",社員情報.[作成日時]"
        xSql = xSql & ",社員情報.[サーバー名]"
        xSql = xSql & ",[M_社員].[企業CD]"
        xSql = xSql & ",[M_社員].[社員CD]"
        xSql = xSql & ",? AS [曜日区分]"
        Call xParameterList.AddNumeric(xWeekKubun, 1, 0)    '曜日区分:Numeric(1, 0)
        xSql = xSql & ",4 AS [ｼﾌﾄ順]"
        xSql = xSql & ",CASE [M_社員].[出勤区分" & xWeekKubun & "] WHEN 0 THEN 0 WHEN 1 THEN 2 END AS [勤務区分]"
        xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] AS [ｼﾌﾄﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[M_社員].[休憩終了時間" & xWeekKubun & "_3] AS [出勤時間]"
        xSql = xSql & ",[M_社員].[出勤時間終了" & xWeekKubun & "] AS [退勤時間]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
        xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
        xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
        xSql = xSql & " AND 社員情報.[サーバー名] = ?"
        xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
        xSql = xSql & " AND ISNULL([M_社員].[出勤時間開始" & xWeekKubun & "], '') <> ''"
        xSql = xSql & " AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "], '') <> ''"
        xSql = xSql & " AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "_2], '') <> ''"
        xSql = xSql & " AND ISNULL([M_社員].[休憩開始時間" & xWeekKubun & "_3], '') <> ''"
        xSql = xSql & " AND [M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xWeekKubun & "] >= 0"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
        Call csSQLMonitorLog("meisai_search_vbs.asp", "afInsertWork_JugyoinShiftSetting", xSql, xParameterList)
        
        'INSERT実行
        If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_JugyoinShiftSetting(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        End If
    Next
    Set xParameterList = Nothing
    
    afInsertWork_JugyoinShiftSetting = True
    
End Function


Function afInsertWork_ShiftPatternDataList(ByVal vdateKikanFrom, ByVal vdateKikanTo)
'************************************************************************
'*  関数名      : Function afInsertWork_ShiftPatternDataList
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]にシフトパターンデータリストを構築する
'*  引数        : ByVal vdateKikanFrom   : 対象期間開始日
'*              : ByVal vdateKikanTo     : 対象期間終了日
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ○「申請/予定をセット」の場合のデータ優先順
'*              : １．入力データ（人員配置ベース）
'*              : ２．申請データ（ｼﾌﾄ申請ベース）
'*              : ３．予定データ（従業員マスタベース）
'*              : ※シフト申請ベースのデータは人件費計算未実施なので対象ﾌﾗｸﾞ＝1
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsertWork_ShiftPatternDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_ｼﾌﾄﾃﾞｰﾀ更新F] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ順]"
    xSql = xSql & ",[複写元年月日]"
    xSql = xSql & ",[複写ﾌﾗｸﾞ]"
    xSql = xSql & ",[退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ",[所属店舗CD]"
    xSql = xSql & ",[所属店舗名称]"
    xSql = xSql & ",[所属部署CD]"
    xSql = xSql & ",[所属部署名称]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾗﾝｸ]"
    xSql = xSql & ",[評価]"
    xSql = xSql & ",[管理区分名称1]"
    xSql = xSql & ",[管理区分名称2]"
    xSql = xSql & ",[管理区分名称3]"
    xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[申請数]"
    xSql = xSql & ",[申請_勤務区分]"
    xSql = xSql & ",[申請_勤務区分種別]"
    xSql = xSql & ",[申請_出勤OKﾌﾗｸﾞ]"
    xSql = xSql & ",[ｺﾒﾝﾄ]"
    xSql = xSql & ",[ｺﾒﾝﾄﾌﾗｸﾞ]"
    xSql = xSql & ",[時間指定ﾌﾗｸﾞ]"
    xSql = xSql & ",[労働時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[休憩時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[社員追加順]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[対象ﾌﾗｸﾞ]"
    xSql = xSql & ",[表示用社員CD]"
    xSql = xSql & ") "
    '--------------------------------------------------
    '入力データ（人員配置ベース）
    '--------------------------------------------------
    xSql = xSql & "SELECT"
    xSql = xSql & " 社員情報.[作成日時]"
    xSql = xSql & ",社員情報.[SESSIONID]"
    xSql = xSql & ",社員情報.[サーバー名]"
    xSql = xSql & ",社員情報.[企業CD]"
    xSql = xSql & ",社員情報.[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(PARTITION BY 社員情報.[企業CD],社員情報.[社員CD],[Z_年月日].[年月日]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 社員情報.[企業CD]"
    xSql = xSql & ",社員情報.[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",CASE WHEN ISNULL(人員配置.[出勤時間], '') >= ? THEN 0 ELSE 1 END"
    Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)
    xSql = xSql & ",ISNULL(人員配置.[出勤時間], '')"
    xSql = xSql & ") AS ｼﾌﾄ順"
    xSql = xSql & ",'0000/00/00' AS 複写元年月日"
    xSql = xSql & ",0 AS [複写ﾌﾗｸﾞ]"
    xSql = xSql & ",CASE WHEN [Z_年月日].[年月日] >= [M_社員].[入社年月日] AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END AS [退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",ISNULL(人員配置.[店舗CD], ?) AS 店舗CD"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & ",ISNULL(人員配置.[部署CD], ?) AS 部署CD"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
    Else
        xSql = xSql & ",ISNULL(人員配置.[部署CD], CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END) AS 部署CD"
    End If
    xSql = xSql & ",ISNULL(人員配置.[勤務区分], 2) AS 勤務区分"
    xSql = xSql & ",ISNULL(人員配置.[出勤時間], '') AS 出勤時間"
    xSql = xSql & ",ISNULL(人員配置.[退勤時間], '') AS 退勤時間"
    xSql = xSql & ",ISNULL(人員配置.[労働時間], 0) AS 労働時間"
    xSql = xSql & ",ISNULL(人員配置.[人件費], 0) AS 人件費"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
    xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
    xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
    xSql = xSql & ",社員情報.[社員区分]"
    xSql = xSql & ",社員情報.[氏名]"
    xSql = xSql & ",社員情報.[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
    xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
    xSql = xSql & ",社員情報.[管理区分名称1]"
    xSql = xSql & ",社員情報.[管理区分名称2]"
    xSql = xSql & ",社員情報.[管理区分名称3]"
    xSql = xSql & ",ISNULL([E_勤怠F].[ｼﾌﾄﾊﾟﾀｰﾝCD], ISNULL(応援入.ｼﾌﾄﾊﾟﾀｰﾝCD, 0)) AS ｼﾌﾄﾊﾟﾀｰﾝCD"
    xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
    xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
    xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
    xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
    xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
    xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
    xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
    xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
    Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '指定範囲開始日:Varchar(10)
    Call xParameterList.AddVarchar(vdateKikanTo, 10)        '指定範囲終了日:Varchar(10)
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 社員追加順"
    xSql = xSql & ",0 AS 表示順"
    xSql = xSql & ",0 AS 対象ﾌﾗｸﾞ"  '※人員配置ベースのデータは対象ﾌﾗｸﾞ＝0
    xSql = xSql & ",社員情報.[表示用社員CD]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '年月日:Varchar(10)
    Call xParameterList.AddVarchar(vdateKikanTo, 10)        '年月日:Varchar(10)
    xSql = xSql & " LEFT JOIN [M_祝祭日] WITH(NOLOCK)"
    xSql = xSql & " ON [M_祝祭日].[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [E_人員配置F] AS 人員配置 WITH(NOLOCK)"
    xSql = xSql & " ON 人員配置.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 人員配置.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND 人員配置.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " AND ISNULL(人員配置.[勤務区分], 2) <> 2"
    xSql = xSql & " LEFT JOIN [E_勤怠F] WITH(NOLOCK)"
    xSql = xSql & " ON [E_勤怠F].[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND [E_勤怠F].[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND [E_勤怠F].[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " AND [E_勤怠F].[店舗CD] = 人員配置.[店舗CD]"
    xSql = xSql & " AND [E_勤怠F].[部署CD] = 人員配置.[部署CD]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日],[店舗CD],[部署CD],MAX([ｼﾌﾄﾊﾟﾀｰﾝCD]) AS ｼﾌﾄﾊﾟﾀｰﾝCD FROM [E_応援F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日],[店舗CD],[部署CD]"
    xSql = xSql & ") AS 応援入"
    xSql = xSql & " ON 応援入.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 応援入.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND 応援入.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " AND 応援入.[店舗CD] = 人員配置.[店舗CD]"
    xSql = xSql & " AND 応援入.[部署CD] = 人員配置.[部署CD]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
    xSql = xSql & ",COUNT(*) AS 申請数"
    xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
    xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",MAX([理由]) AS 理由"
    xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
    xSql = xSql & ") AS シフト申請"
    xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
    xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
    xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
    xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
    xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
    xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
    xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
    xSql = xSql & " AND 社員情報.[サーバー名] = ?"
    xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    If apintExecKubun = P_CON_EXEC_KUBUN_REFER Then
        'シフトを作成する（申請/予定をセット）
        xSql = xSql & " AND "
        xSql = xSql & "(ISNULL(人員配置.[勤務区分], 2) <> 2"    '公休以外
        xSql = xSql & " OR "                                    ' OR
            xSql = xSql & "(ISNULL(人員配置.[勤務区分], 2) = 2" '公休ならば、申請/予定が存在しないこと
            xSql = xSql & " AND NOT"
                xSql = xSql & "([Z_年月日].[年月日] >= [M_社員].[入社年月日] AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
                xSql = xSql & " AND "
                    xSql = xSql & "("
                        xSql = xSql & "(EXISTS "
                            xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請F] AS シフト申請データ WITH(NOLOCK)"
                            xSql = xSql & " WHERE シフト申請データ.[企業CD] = 社員情報.[企業CD]"
                            xSql = xSql & " AND シフト申請データ.[社員CD] = 社員情報.[社員CD]"
                            xSql = xSql & " AND シフト申請データ.[年月日] = [Z_年月日].[年月日]"
                            xSql = xSql & " AND シフト申請データ.[店舗CD] = ?"
                            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
                            If apintBusho > 0 Then
                                xSql = xSql & " AND シフト申請データ.[部署CD] = ?"
                                Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
                            Else
                                xSql = xSql & " AND シフト申請データ.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
                            End If
                            xSql = xSql & ")"
                        xSql = xSql & ")"
                    xSql = xSql & " OR "
                        xSql = xSql & "(ISNULL(シフト申請.申請数, 0) = 0"
                        xSql = xSql & " AND"
                        xSql = xSql & " EXISTS "
                            xSql = xSql & "(SELECT * FROM [WE_従業員シフト設定] WITH(NOLOCK)"
                            xSql = xSql & " WHERE [WE_従業員シフト設定].[SESSIONID] = 社員情報.[SESSIONID]"
                            xSql = xSql & " AND [WE_従業員シフト設定].[作成日時] = 社員情報.[作成日時]"
                            xSql = xSql & " AND [WE_従業員シフト設定].[サーバー名] = 社員情報.[サーバー名]"
                            xSql = xSql & " AND [WE_従業員シフト設定].[企業CD] = 社員情報.[企業CD]"
                            xSql = xSql & " AND [WE_従業員シフト設定].[社員CD] = 社員情報.[社員CD]"
                            xSql = xSql & " AND [WE_従業員シフト設定].[曜日区分] ="
                            xSql = xSql & " CASE WHEN [M_祝祭日].[年月日] IS NULL"
                            xSql = xSql & " THEN DATEPART(WEEKDAY, [Z_年月日].[年月日]) - 1"
                            xSql = xSql & " ELSE 7"
                            xSql = xSql & " END"
                            xSql = xSql & ")"
                        xSql = xSql & ")"
                    xSql = xSql & ")"
                xSql = xSql & ")"
            xSql = xSql & ")"
        xSql = xSql & ")"

        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        '--------------------------------------------------
        '申請データ（ｼﾌﾄ申請ベース）
        '--------------------------------------------------
        xSql = xSql & "SELECT"
        xSql = xSql & " 社員情報.[作成日時]"
        xSql = xSql & ",社員情報.[SESSIONID]"
        xSql = xSql & ",社員情報.[サーバー名]"
        xSql = xSql & ",社員情報.[企業CD]"
        xSql = xSql & ",社員情報.[社員CD]"
        xSql = xSql & ",[Z_年月日].[年月日]"
        xSql = xSql & ",ROW_NUMBER() OVER "
        xSql = xSql & "(PARTITION BY 社員情報.[企業CD],社員情報.[社員CD],[Z_年月日].[年月日]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 社員情報.[企業CD]"
        xSql = xSql & ",社員情報.[社員CD]"
        xSql = xSql & ",[Z_年月日].[年月日]"
        xSql = xSql & ",CASE WHEN ISNULL(シフト申請データ.[出勤時間], '') >= ? THEN 0 ELSE 1 END"
        Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)
        xSql = xSql & ",ISNULL(シフト申請データ.[出勤時間], '')"
        xSql = xSql & ") AS ｼﾌﾄ順"
        xSql = xSql & ",'0000/00/00' AS 複写元年月日"
        xSql = xSql & ",1 AS [複写ﾌﾗｸﾞ]" '※複写フラグは入力支援の利用フラグとして使用
        xSql = xSql & ",CASE WHEN [Z_年月日].[年月日] >= [M_社員].[入社年月日] AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS [退職者ﾌﾗｸﾞ]"
        xSql = xSql & ",ISNULL(シフト申請データ.[店舗CD], ?) AS 店舗CD"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
        If apintBusho > 0 Then
            xSql = xSql & ",ISNULL(シフト申請データ.[部署CD], ?) AS 部署CD"
            Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
        Else
            xSql = xSql & ",ISNULL(シフト申請データ.[部署CD], CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END) AS 部署CD"
        End If
        xSql = xSql & ",CASE WHEN ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) = 1"
        xSql = xSql & " THEN 2"
        xSql = xSql & " ELSE ISNULL(シフト申請.勤務区分, 2)"
        xSql = xSql & " END AS 勤務区分"
        xSql = xSql & ",CASE WHEN ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) = 1 THEN '' ELSE ISNULL(NULLIF(シフト申請データ.[出勤時間],'99:99'), '') END AS 出勤時間"
        xSql = xSql & ",CASE WHEN ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) = 1 THEN '' ELSE ISNULL(NULLIF(シフト申請データ.[退勤時間],'99:99'), '') END AS 退勤時間"
        xSql = xSql & ",0 AS 労働時間"
        xSql = xSql & ",0 AS 人件費"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
        xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
        xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
        xSql = xSql & ",社員情報.[社員区分]"
        xSql = xSql & ",社員情報.[氏名]"
        xSql = xSql & ",社員情報.[生年月日ﾌﾗｸﾞ]"
        xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
        xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
        xSql = xSql & ",社員情報.[管理区分名称1]"
        xSql = xSql & ",社員情報.[管理区分名称2]"
        xSql = xSql & ",社員情報.[管理区分名称3]"
        xSql = xSql & ",0 AS ｼﾌﾄﾊﾟﾀｰﾝCD"
        xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
        xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
        xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
        xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
        xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
        xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
        xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
        xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
        xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
        Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '指定範囲開始日:Varchar(10)
        Call xParameterList.AddVarchar(vdateKikanTo, 10)        '指定範囲終了日:Varchar(10)
        xSql = xSql & ")"
        xSql = xSql & " THEN 1"
        xSql = xSql & " ELSE 0"
        xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 社員追加順"
        xSql = xSql & ",0 AS 表示順"
        xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ"  '※シフト申請ベースのデータは人件費計算未実施なので対象ﾌﾗｸﾞ＝1
        xSql = xSql & ",社員情報.[表示用社員CD]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
        xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
        xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vdateKikanTo, 10)        '年月日:Varchar(10)
        xSql = xSql & " LEFT JOIN [E_ｼﾌﾄ申請F] AS シフト申請データ WITH(NOLOCK)"
        xSql = xSql & " ON シフト申請データ.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND シフト申請データ.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND シフト申請データ.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
        xSql = xSql & ",COUNT(*) AS 申請数"
        xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
        xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
        xSql = xSql & ",MAX([理由]) AS 理由"
        xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
        xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
        xSql = xSql & ") AS シフト申請"
        xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
        xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
        xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
        xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
        xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
        xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
        xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
        xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
        xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
        xSql = xSql & " AND 社員情報.[サーバー名] = ?"
        xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
        xSql = xSql & " AND [Z_年月日].[年月日] >= [M_社員].[入社年月日]"
        xSql = xSql & " AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
        xSql = xSql & " AND シフト申請データ.[店舗CD] = ?"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
        If apintBusho > 0 Then
            xSql = xSql & " AND シフト申請データ.[部署CD] = ?"
            Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
        Else
            xSql = xSql & " AND シフト申請データ.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
        End If
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [E_人員配置F] AS 人員配置 WITH(NOLOCK)"
        xSql = xSql & " WHERE 人員配置.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 人員配置.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND 人員配置.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " AND ISNULL(人員配置.[勤務区分], 2) <> 2"
        xSql = xSql & ")"
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        '--------------------------------------------------
        '予定データ（従業員マスタベース）
        '--------------------------------------------------
        xSql = xSql & "SELECT"
        xSql = xSql & " 社員情報.[作成日時]"
        xSql = xSql & ",社員情報.[SESSIONID]"
        xSql = xSql & ",社員情報.[サーバー名]"
        xSql = xSql & ",社員情報.[企業CD]"
        xSql = xSql & ",社員情報.[社員CD]"
        xSql = xSql & ",[Z_年月日].[年月日]"
        xSql = xSql & ",[WE_従業員シフト設定].[ｼﾌﾄ順]"
        xSql = xSql & ",'0000/00/00' AS 複写元年月日"
        xSql = xSql & ",1 AS [複写ﾌﾗｸﾞ]" '※複写フラグは入力支援の利用フラグとして使用
        xSql = xSql & ",CASE WHEN [Z_年月日].[年月日] >= [M_社員].[入社年月日] AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS [退職者ﾌﾗｸﾞ]"
        xSql = xSql & ",? AS 店舗CD"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
        If apintBusho > 0 Then
            xSql = xSql & ",? AS 部署CD"
            Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
        Else
            xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 部署CD"
        End If
        xSql = xSql & ",ISNULL([WE_従業員シフト設定].[勤務区分], 2) AS 勤務区分"
        xSql = xSql & ",ISNULL([WE_従業員シフト設定].[出勤時間], '') AS 出勤時間"
        xSql = xSql & ",ISNULL([WE_従業員シフト設定].[退勤時間], '') AS 退勤時間"
        xSql = xSql & ",0 AS 労働時間"
        xSql = xSql & ",0 AS 人件費"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
        xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
        xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
        xSql = xSql & ",社員情報.[社員区分]"
        xSql = xSql & ",社員情報.[氏名]"
        xSql = xSql & ",社員情報.[生年月日ﾌﾗｸﾞ]"
        xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
        xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
        xSql = xSql & ",社員情報.[管理区分名称1]"
        xSql = xSql & ",社員情報.[管理区分名称2]"
        xSql = xSql & ",社員情報.[管理区分名称3]"
        xSql = xSql & ",ISNULL([WE_従業員シフト設定].[ｼﾌﾄﾊﾟﾀｰﾝCD], 0) AS ｼﾌﾄﾊﾟﾀｰﾝCD"
        xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
        xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
        xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
        xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
        xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
        xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
        xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
        xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
        xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
        Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '指定範囲開始日:Varchar(10)
        Call xParameterList.AddVarchar(vdateKikanTo, 10)        '指定範囲終了日:Varchar(10)
        xSql = xSql & ")"
        xSql = xSql & " THEN 1"
        xSql = xSql & " ELSE 0"
        xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 社員追加順"
        xSql = xSql & ",0 AS 表示順"
        xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ"  '※従業員シフト設定ベースのデータは人件費計算未実施なので対象ﾌﾗｸﾞ＝1
        xSql = xSql & ",社員情報.[表示用社員CD]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
        xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
        xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vdateKikanTo, 10)        '年月日:Varchar(10)
        xSql = xSql & " LEFT JOIN [M_祝祭日] WITH(NOLOCK)"
        xSql = xSql & " ON [M_祝祭日].[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " LEFT JOIN [WE_従業員シフト設定] WITH(NOLOCK)"
        xSql = xSql & " ON [WE_従業員シフト設定].[SESSIONID] = 社員情報.[SESSIONID]"
        xSql = xSql & " AND [WE_従業員シフト設定].[作成日時] = 社員情報.[作成日時]"
        xSql = xSql & " AND [WE_従業員シフト設定].[サーバー名] = 社員情報.[サーバー名]"
        xSql = xSql & " AND [WE_従業員シフト設定].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [WE_従業員シフト設定].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND [WE_従業員シフト設定].[曜日区分] ="
        xSql = xSql & " CASE WHEN [M_祝祭日].[年月日] IS NULL"
        xSql = xSql & " THEN DATEPART(WEEKDAY, [Z_年月日].[年月日]) - 1"
        xSql = xSql & " ELSE 7"
        xSql = xSql & " END"
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
        xSql = xSql & ",COUNT(*) AS 申請数"
        xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
        xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
        xSql = xSql & ",MAX([理由]) AS 理由"
        xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
        xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
        xSql = xSql & ") AS シフト申請"
        xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
        xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
        xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
        xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
        xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
        xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
        xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
        xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
        xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
        xSql = xSql & " AND 社員情報.[サーバー名] = ?"
        xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
        xSql = xSql & " AND [Z_年月日].[年月日] >= [M_社員].[入社年月日]"
        xSql = xSql & " AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
        xSql = xSql & " AND [WE_従業員シフト設定].[ｼﾌﾄ順] > 0"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [E_人員配置F] AS 人員配置 WITH(NOLOCK)"
        xSql = xSql & " WHERE 人員配置.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 人員配置.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND 人員配置.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " AND ISNULL(人員配置.[勤務区分], 2) <> 2"
        xSql = xSql & ")"
        xSql = xSql & " AND ISNULL(シフト申請.申請数, 0) = 0"
    End If
    Call csSQLMonitorLog("meisai_search_vbs.asp", "afInsertWork_ShiftPatternDataList", xSql, xParameterList)
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_ShiftPatternDataList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsertWork_ShiftPatternDataList = True
    
End Function


Function afInsertWork_ShiftPatternCopyDataList(ByVal vdateKikanFrom, ByVal vdateKikanTo, ByVal vintCopyDateDiff)
'************************************************************************
'*  関数名      : Function afInsertWork_ShiftPatternCopyDataList
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]に複写先のシフトパターンデータリストを構築する
'*  引数        : ByVal vdateKikanFrom   : 対象期間開始日
'*              : ByVal vdateKikanTo     : 対象期間終了日
'*              : ByVal vintCopyDateDiff : 複写元年月日とのDateDiff
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ※シフト申請ベースのデータは人件費計算未実施なので対象ﾌﾗｸﾞ＝1
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsertWork_ShiftPatternCopyDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_ｼﾌﾄﾃﾞｰﾀ更新F] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ順]"
    xSql = xSql & ",[複写元年月日]"
    xSql = xSql & ",[複写ﾌﾗｸﾞ]"
    xSql = xSql & ",[退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ",[所属店舗CD]"
    xSql = xSql & ",[所属店舗名称]"
    xSql = xSql & ",[所属部署CD]"
    xSql = xSql & ",[所属部署名称]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾗﾝｸ]"
    xSql = xSql & ",[評価]"
    xSql = xSql & ",[管理区分名称1]"
    xSql = xSql & ",[管理区分名称2]"
    xSql = xSql & ",[管理区分名称3]"
    xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[申請数]"
    xSql = xSql & ",[申請_勤務区分]"
    xSql = xSql & ",[申請_勤務区分種別]"
    xSql = xSql & ",[申請_出勤OKﾌﾗｸﾞ]"
    xSql = xSql & ",[ｺﾒﾝﾄ]"
    xSql = xSql & ",[ｺﾒﾝﾄﾌﾗｸﾞ]"
    xSql = xSql & ",[時間指定ﾌﾗｸﾞ]"
    xSql = xSql & ",[労働時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[休憩時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[社員追加順]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[対象ﾌﾗｸﾞ]"
    xSql = xSql & ",[表示用社員CD]"
    xSql = xSql & ") "
    '--------------------------------------------------
    '複写元データ（ワークテーブルベース）
    '--------------------------------------------------
    xSql = xSql & "SELECT"
    xSql = xSql & " 社員情報.[作成日時]"
    xSql = xSql & ",社員情報.[SESSIONID]"
    xSql = xSql & ",社員情報.[サーバー名]"
    xSql = xSql & ",社員情報.[企業CD]"
    xSql = xSql & ",社員情報.[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(PARTITION BY 社員情報.[企業CD],社員情報.[社員CD],[Z_年月日].[年月日]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 社員情報.[企業CD]"
    xSql = xSql & ",社員情報.[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",CASE WHEN ISNULL(複写元.[出勤時間], '') >= ? THEN 0 ELSE 1 END"
    Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)
    xSql = xSql & ",ISNULL(複写元.[出勤時間], '')"
    xSql = xSql & ") AS ｼﾌﾄ順"
    xSql = xSql & ",CONVERT(VARCHAR, DATEADD(day, ?, [Z_年月日].[年月日]), 111) AS 複写元年月日"
    Call xParameterList.AddInteger(vintCopyDateDiff)    '日数差
    xSql = xSql & ",CASE WHEN 複写元.[年月日] IS NOT NULL THEN 1 ELSE 0 END AS [複写ﾌﾗｸﾞ]" '※複写フラグは入力支援の利用フラグとして使用
    xSql = xSql & ",CASE WHEN [Z_年月日].[年月日] >= [M_社員].[入社年月日] AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END AS [退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",ISNULL(複写元.[店舗CD], ?) AS 店舗CD"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & ",ISNULL(複写元.[部署CD], ?) AS 部署CD"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
    Else
        xSql = xSql & ",ISNULL(複写元.[部署CD], CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END) AS 部署CD"
    End If
    xSql = xSql & ",ISNULL(複写元.[勤務区分], 2) AS 勤務区分"
    xSql = xSql & ",ISNULL(複写元.[出勤時間], '') AS 出勤時間"
    xSql = xSql & ",ISNULL(複写元.[退勤時間], '') AS 退勤時間"
    xSql = xSql & ",ISNULL(複写元.[労働時間], 0) AS 労働時間"
    xSql = xSql & ",ISNULL(複写元.[人件費], 0) AS 人件費"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
    xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
    xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
    xSql = xSql & ",社員情報.[社員区分]"
    xSql = xSql & ",社員情報.[氏名]"
    xSql = xSql & ",社員情報.[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
    xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
    xSql = xSql & ",社員情報.[管理区分名称1]"
    xSql = xSql & ",社員情報.[管理区分名称2]"
    xSql = xSql & ",社員情報.[管理区分名称3]"
    xSql = xSql & ",ISNULL(複写元.[ｼﾌﾄﾊﾟﾀｰﾝCD], 0) AS ｼﾌﾄﾊﾟﾀｰﾝCD"
    xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
    xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
    xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
    xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
    xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
    xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
    xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
    xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
    Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '指定範囲開始日:Varchar(10)
    Call xParameterList.AddVarchar(vdateKikanTo, 10)        '指定範囲終了日:Varchar(10)
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 社員追加順"
    xSql = xSql & ",0 AS 表示順"
    xSql = xSql & ",0 AS 対象ﾌﾗｸﾞ"  '※複写元のデータは人員配置ベースなので対象ﾌﾗｸﾞ＝0
    xSql = xSql & ",社員情報.[表示用社員CD]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '年月日:Varchar(10)
    Call xParameterList.AddVarchar(vdateKikanTo, 10)        '年月日:Varchar(10)
    xSql = xSql & " LEFT JOIN [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 複写元 WITH(NOLOCK)"
    xSql = xSql & " ON 複写元.[作成日時] = 社員情報.[作成日時]"
    xSql = xSql & " AND 複写元.[SESSIONID] = 社員情報.[SESSIONID]"
    xSql = xSql & " AND 複写元.[サーバー名] = 社員情報.[サーバー名]"
    xSql = xSql & " AND 複写元.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 複写元.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND 複写元.[年月日] = CONVERT(VARCHAR, DATEADD(day, ?, [Z_年月日].[年月日]), 111)"
    Call xParameterList.AddInteger(vintCopyDateDiff)    '日数差
    xSql = xSql & " AND ISNULL(複写元.[勤務区分], 2) <> 2"
    xSql = xSql & " AND [Z_年月日].[年月日] >= [M_社員].[入社年月日]"
    xSql = xSql & " AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
    xSql = xSql & ",COUNT(*) AS 申請数"
    xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
    xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",MAX([理由]) AS 理由"
    xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
    xSql = xSql & ") AS シフト申請"
    xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
    xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
    xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
    xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
    xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
    xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
    xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
    xSql = xSql & " AND 社員情報.[サーバー名] = ?"
    xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Select Case apintDispTypeCopyTo
    Case P_CON_DISP_TYPE_COPYTO_SAKI
        '複写先情報を優先して表示する'
        xSql = xSql & " AND NOT EXISTS"
        xSql = xSql & "(SELECT * FROM [E_人員配置F] AS 人員配置 WITH(NOLOCK)"
        xSql = xSql & " WHERE 人員配置.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 人員配置.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND 人員配置.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " AND ISNULL(人員配置.[勤務区分], 2) <> 2"
        xSql = xSql & ")"
    Case P_CON_DISP_TYPE_COPYTO_APPLY_REST
        '複写先申請情報（休暇のみ）を優先して表示する'
        xSql = xSql & " AND NOT (EXISTS"
        xSql = xSql & "(SELECT * FROM [E_人員配置F] AS 人員配置 WITH(NOLOCK)"
        xSql = xSql & " WHERE 人員配置.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 人員配置.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND 人員配置.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " AND ISNULL(人員配置.[勤務区分], 2) <> 2"
        xSql = xSql & ")"
        xSql = xSql & " OR (ISNULL(シフト申請.申請数, 0) > 0 AND ISNULL(勤務区分設定.種別, 0) = 1)"
        xSql = xSql & ")"
    Case P_CON_DISP_TYPE_COPYTO_APPLY
        '複写先申請情報を優先して表示する'
        xSql = xSql & " AND NOT (EXISTS"
        xSql = xSql & "(SELECT * FROM [E_人員配置F] AS 人員配置 WITH(NOLOCK)"
        xSql = xSql & " WHERE 人員配置.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 人員配置.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND 人員配置.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " AND ISNULL(人員配置.[勤務区分], 2) <> 2"
        xSql = xSql & ")"
        xSql = xSql & " OR ISNULL(シフト申請.申請数, 0) > 0"
        xSql = xSql & ")"
    End Select
    If apintDispTypeCopyTo <> P_CON_DISP_TYPE_COPYTO_MOTO Then
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        '--------------------------------------------------
        '入力データ（人員配置ベース）
        '--------------------------------------------------
        xSql = xSql & "SELECT"
        xSql = xSql & " 社員情報.[作成日時]"
        xSql = xSql & ",社員情報.[SESSIONID]"
        xSql = xSql & ",社員情報.[サーバー名]"
        xSql = xSql & ",社員情報.[企業CD]"
        xSql = xSql & ",社員情報.[社員CD]"
        xSql = xSql & ",[Z_年月日].[年月日]"
        xSql = xSql & ",ROW_NUMBER() OVER "
        xSql = xSql & "(PARTITION BY 社員情報.[企業CD],社員情報.[社員CD],[Z_年月日].[年月日]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " 社員情報.[企業CD]"
        xSql = xSql & ",社員情報.[社員CD]"
        xSql = xSql & ",[Z_年月日].[年月日]"
        xSql = xSql & ",CASE WHEN ISNULL(人員配置.[出勤時間], '') >= ? THEN 0 ELSE 1 END"
        Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)
        xSql = xSql & ",ISNULL(人員配置.[出勤時間], '')"
        xSql = xSql & ") AS ｼﾌﾄ順"
        xSql = xSql & ",CONVERT(VARCHAR, DATEADD(day, ?, [Z_年月日].[年月日]), 111) AS 複写元年月日"
        Call xParameterList.AddInteger(vintCopyDateDiff)    '日数差
        xSql = xSql & ",0 AS [複写ﾌﾗｸﾞ]"
        xSql = xSql & ",CASE WHEN [Z_年月日].[年月日] >= [M_社員].[入社年月日] AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS [退職者ﾌﾗｸﾞ]"
        xSql = xSql & ",ISNULL(人員配置.[店舗CD], ?) AS 店舗CD"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
        If apintBusho > 0 Then
            xSql = xSql & ",ISNULL(人員配置.[部署CD], ?) AS 部署CD"
            Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
        Else
            xSql = xSql & ",ISNULL(人員配置.[部署CD], CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END) AS 部署CD"
        End If
        xSql = xSql & ",ISNULL(人員配置.[勤務区分], 2) AS 勤務区分"
        xSql = xSql & ",ISNULL(人員配置.[出勤時間], '') AS 出勤時間"
        xSql = xSql & ",ISNULL(人員配置.[退勤時間], '') AS 退勤時間"
        xSql = xSql & ",ISNULL(人員配置.[労働時間], 0) AS 労働時間"
        xSql = xSql & ",ISNULL(人員配置.[人件費], 0) AS 人件費"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
        xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
        xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
        xSql = xSql & ",社員情報.[社員区分]"
        xSql = xSql & ",社員情報.[氏名]"
        xSql = xSql & ",社員情報.[生年月日ﾌﾗｸﾞ]"
        xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
        xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
        xSql = xSql & ",社員情報.[管理区分名称1]"
        xSql = xSql & ",社員情報.[管理区分名称2]"
        xSql = xSql & ",社員情報.[管理区分名称3]"
        xSql = xSql & ",ISNULL([E_勤怠F].[ｼﾌﾄﾊﾟﾀｰﾝCD], 0) AS ｼﾌﾄﾊﾟﾀｰﾝCD"
        xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
        xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
        xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
        xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
        xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
        xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
        xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
        xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
        xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
        Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '指定範囲開始日:Varchar(10)
        Call xParameterList.AddVarchar(vdateKikanTo, 10)        '指定範囲終了日:Varchar(10)
        xSql = xSql & ")"
        xSql = xSql & " THEN 1"
        xSql = xSql & " ELSE 0"
        xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 社員追加順"
        xSql = xSql & ",0 AS 表示順"
        xSql = xSql & ",0 AS 対象ﾌﾗｸﾞ"  '※人員配置ベースのデータは対象ﾌﾗｸﾞ＝0
        xSql = xSql & ",社員情報.[表示用社員CD]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
        xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
        xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vdateKikanTo, 10)        '年月日:Varchar(10)
        xSql = xSql & " LEFT JOIN [E_勤怠F] WITH(NOLOCK)"
        xSql = xSql & " ON [E_勤怠F].[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND [E_勤怠F].[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND [E_勤怠F].[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " LEFT JOIN [E_人員配置F] AS 人員配置 WITH(NOLOCK)"
        xSql = xSql & " ON 人員配置.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 人員配置.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND 人員配置.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " AND ISNULL(人員配置.[勤務区分], 2) <> 2"
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
        xSql = xSql & ",COUNT(*) AS 申請数"
        xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
        xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
        xSql = xSql & ",MAX([理由]) AS 理由"
        xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
        xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
        xSql = xSql & ") AS シフト申請"
        xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
        xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
        xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
        xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
        xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
        xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
        xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
        xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
        xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
        xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
        xSql = xSql & " AND 社員情報.[サーバー名] = ?"
        xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
        xSql = xSql & " AND 人員配置.[年月日] IS NOT NULL"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
        Select Case apintDispTypeCopyTo
        Case P_CON_DISP_TYPE_COPYTO_APPLY_REST
            '複写先申請情報（休暇のみ）を優先して表示する'
            xSql = xSql & " AND NOT (ISNULL(シフト申請.申請数, 0) > 0 AND ISNULL(勤務区分設定.種別, 0) = 1)"
        Case P_CON_DISP_TYPE_COPYTO_APPLY
            '複写先申請情報を優先して表示する'
            xSql = xSql & " AND NOT (ISNULL(シフト申請.申請数, 0) > 0)"
        End Select
        If apintDispTypeCopyTo <> P_CON_DISP_TYPE_COPYTO_SAKI Then
            xSql = xSql & " "
            xSql = xSql & "UNION ALL"
            xSql = xSql & " "
            '--------------------------------------------------
            '申請データ（ｼﾌﾄ申請ベース）
            '--------------------------------------------------
            xSql = xSql & "SELECT"
            xSql = xSql & " 社員情報.[作成日時]"
            xSql = xSql & ",社員情報.[SESSIONID]"
            xSql = xSql & ",社員情報.[サーバー名]"
            xSql = xSql & ",社員情報.[企業CD]"
            xSql = xSql & ",社員情報.[社員CD]"
            xSql = xSql & ",[Z_年月日].[年月日]"
            xSql = xSql & ",ROW_NUMBER() OVER "
            xSql = xSql & "(PARTITION BY 社員情報.[企業CD],社員情報.[社員CD],[Z_年月日].[年月日]"
            xSql = xSql & " ORDER BY"
            xSql = xSql & " 社員情報.[企業CD]"
            xSql = xSql & ",社員情報.[社員CD]"
            xSql = xSql & ",[Z_年月日].[年月日]"
            xSql = xSql & ",CASE WHEN ISNULL(シフト申請データ.[出勤時間], '') >= ? THEN 0 ELSE 1 END"
            Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)
            xSql = xSql & ",ISNULL(シフト申請データ.[出勤時間], '')"
            xSql = xSql & ") AS ｼﾌﾄ順"
            xSql = xSql & ",CONVERT(VARCHAR, DATEADD(day, ?, [Z_年月日].[年月日]), 111) AS 複写元年月日"
            Call xParameterList.AddInteger(vintCopyDateDiff)    '日数差
            xSql = xSql & ",CASE WHEN シフト申請データ.[年月日] IS NOT NULL THEN 1 ELSE 0 END AS [複写ﾌﾗｸﾞ]" '※複写フラグは入力支援の利用フラグとして使用
            xSql = xSql & ",CASE WHEN [Z_年月日].[年月日] >= [M_社員].[入社年月日] AND [Z_年月日].[年月日] <= [M_社員].[退社年月日]"
            xSql = xSql & " THEN 0"
            xSql = xSql & " ELSE 1"
            xSql = xSql & " END AS [退職者ﾌﾗｸﾞ]"
            xSql = xSql & ",ISNULL(シフト申請データ.[店舗CD], ?) AS 店舗CD"
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
            If apintBusho > 0 Then
                xSql = xSql & ",ISNULL(シフト申請データ.[部署CD], ?) AS 部署CD"
                Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
            Else
                xSql = xSql & ",ISNULL(シフト申請データ.[部署CD], CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END) AS 部署CD"
            End If
            xSql = xSql & ",ISNULL(シフト申請データ.[勤務区分], 2) AS 勤務区分"
            xSql = xSql & ",CASE WHEN ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) = 1 THEN '' ELSE ISNULL(NULLIF(シフト申請データ.[出勤時間],'99:99'), '') END AS 出勤時間"
            xSql = xSql & ",CASE WHEN ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) = 1 THEN '' ELSE ISNULL(NULLIF(シフト申請データ.[退勤時間],'99:99'), '') END AS 退勤時間"
            xSql = xSql & ",0 AS 労働時間"
            xSql = xSql & ",0 AS 人件費"
            xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
            xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
            xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
            xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
            xSql = xSql & ",社員情報.[社員区分]"
            xSql = xSql & ",社員情報.[氏名]"
            xSql = xSql & ",社員情報.[生年月日ﾌﾗｸﾞ]"
            xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
            xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
            xSql = xSql & ",社員情報.[管理区分名称1]"
            xSql = xSql & ",社員情報.[管理区分名称2]"
            xSql = xSql & ",社員情報.[管理区分名称3]"
            xSql = xSql & ",0 AS ｼﾌﾄﾊﾟﾀｰﾝCD"
            xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
            xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
            xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
            xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
            xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
            xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
            xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
            xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
            xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
            xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
            xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
            Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '指定範囲開始日:Varchar(10)
            Call xParameterList.AddVarchar(vdateKikanTo, 10)        '指定範囲終了日:Varchar(10)
            xSql = xSql & ")"
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
            xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
            xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
            xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
            xSql = xSql & ",0 AS 社員追加順"
            xSql = xSql & ",0 AS 表示順"
            xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ"  '※シフト申請ベースのデータは人件費計算未実施なので対象ﾌﾗｸﾞ＝1
            xSql = xSql & ",社員情報.[表示用社員CD]"
            xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
            xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
            xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
            xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
            xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
            xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
            Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '年月日:Varchar(10)
            Call xParameterList.AddVarchar(vdateKikanTo, 10)        '年月日:Varchar(10)
            xSql = xSql & " LEFT JOIN [E_ｼﾌﾄ申請F] AS シフト申請データ WITH(NOLOCK)"
            xSql = xSql & " ON シフト申請データ.[企業CD] = 社員情報.[企業CD]"
            xSql = xSql & " AND シフト申請データ.[社員CD] = 社員情報.[社員CD]"
            xSql = xSql & " AND シフト申請データ.[年月日] = [Z_年月日].[年月日]"
            xSql = xSql & " LEFT JOIN "
            xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
            xSql = xSql & ",COUNT(*) AS 申請数"
            xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
            xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
            xSql = xSql & ",MAX([理由]) AS 理由"
            xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
            xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
            xSql = xSql & ") AS シフト申請"
            xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
            xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
            xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
            xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
            xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
            xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
            xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
            Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
            xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
            xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
            xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
            xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
            xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
            xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
            xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
            xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
            xSql = xSql & " AND 社員情報.[サーバー名] = ?"
            xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
            Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
            Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
            Select Case apintDispTypeCopyTo
            Case P_CON_DISP_TYPE_COPYTO_APPLY_REST
                '複写先申請情報（休暇のみ）を優先して表示する'
                xSql = xSql & " AND ISNULL(シフト申請.申請数, 0) > 0"
                xSql = xSql & " AND ISNULL(勤務区分設定.種別, 0) = 1"
            Case P_CON_DISP_TYPE_COPYTO_APPLY
                '複写先申請情報を優先して表示する'
                xSql = xSql & " AND ISNULL(シフト申請.申請数, 0) > 0"
            End Select
        End If
    End If
    Call csSQLMonitorLog("meisai_search_vbs.asp", "afInsertWork_ShiftPatternCopyDataList", xSql, xParameterList)
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_ShiftPatternCopyDataList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsertWork_ShiftPatternCopyDataList = True
    
End Function


Function afUpdateWork_PatternCode()
'************************************************************************
'*  関数名      : Function afUpdateWork_PatternCode
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]のパターンCDを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateWork_PatternCode = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WE_ｼﾌﾄﾃﾞｰﾀ更新F] SET"
    xSql = xSql & " [ｼﾌﾄﾊﾟﾀｰﾝCD] = 0"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 1"
    xSql = xSql & ")"
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_PatternCode(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateWork_PatternCode = True
    
End Function


Function afUpdateWork_ApplyDataWorkTime()
'************************************************************************
'*  関数名      : Function afUpdateWork_ApplyDataWorkTime
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の労働時間を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ※申請データ分
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIsHoliday
    Dim xRcdCount
    
    afUpdateWork_ApplyDataWorkTime = False
    
    xIsHoliday = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WE_ｼﾌﾄﾃﾞｰﾀ更新F] SET"
    xSql = xSql & " [労働時間] = ("
    xSql = xSql & "(CONVERT(NUMERIC, LEFT(退勤時間, 2)) * 60 + CONVERT(NUMERIC, RIGHT(退勤時間, 2)) + CASE WHEN 退勤時間 < 出勤時間 THEN 1440 ELSE 0 END)"
    xSql = xSql & " - "
    xSql = xSql & "(CONVERT(NUMERIC, LEFT(出勤時間, 2)) * 60 + CONVERT(NUMERIC, RIGHT(出勤時間, 2)))"
    xSql = xSql & ") / 60"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [対象ﾌﾗｸﾞ] = 1"
    xSql = xSql & " AND [出勤時間] <> ''"
    xSql = xSql & " AND [退勤時間] <> ''"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_ApplyDataWorkTime(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateWork_ApplyDataWorkTime = True
    
End Function


Function afUpdateWork_SortOrder()
'************************************************************************
'*  関数名      : Function afUpdateWork_SortOrder
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の表示順を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ※従業員単位で設定
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.9.03  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIsHoliday
    Dim xRcdCount
    
    afUpdateWork_SortOrder = False
    
    xIsHoliday = False
    
    Set xParameterList = New ParameterList
    If apintSortOrder = P_CON_SORT_ORDER_PATTERN Then
        'SQL文(祝祭日判定)
        xSql = "SELECT * FROM [M_祝祭日] WITH(NOLOCK) WHERE [年月日] = ?"
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
        
        Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdateWork_SortOrder(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
            Set xParameterList = Nothing
            apintResultCode = G_CON_RESULT_CODE_NG
            Exit Function
        Case SQL_DATA_NONE
        Case Else
            'SQL_SUCCESS
            xIsHoliday = True
        End Select
        xParameterList.Clear()
    End If
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WE_ｼﾌﾄﾃﾞｰﾀ更新F] SET"
    xSql = xSql & " [表示順] = 社員単位データ.表示順"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " シフト社員.[作成日時]"
    xSql = xSql & ",シフト社員.[SESSIONID]"
    xSql = xSql & ",シフト社員.[サーバー名]"
    xSql = xSql & ",シフト社員.[企業CD]"
    xSql = xSql & ",シフト社員.[社員CD]"
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " シフト社員.[作成日時]"
    xSql = xSql & ",シフト社員.[SESSIONID]"
    xSql = xSql & ",シフト社員.[サーバー名]"
    xSql = xSql & " ORDER BY"
    '店舗部署の場合のみ
    If (apintSortOrder = P_CON_SORT_ORDER_BUSHO) and (apintFlagManageBusho = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
        xSql = xSql & " ISNULL(部署表示順,9999),"
    End If
    xSql = xSql & " ISNULL(ソート用データ.ソートキー, 999999999)"
    xSql = xSql & ",シフト社員.[社員区分]"
    xSql = xSql & ",シフト社員.[表示用社員CD]"
    xSql = xSql & ") AS 表示順"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS シフト社員"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " シフトデータ.[作成日時]"
    xSql = xSql & ",シフトデータ.[SESSIONID]"
    xSql = xSql & ",シフトデータ.[サーバー名]"
    xSql = xSql & ",シフトデータ.[企業CD]"
    xSql = xSql & ",シフトデータ.[社員CD]"
    Select Case apintSortOrder
    Case P_CON_SORT_ORDER_PATTERN
        xSql = xSql & ",ISNULL([M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順] * 100000 + [M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD], 999999999) AS ソートキー"
    Case P_CON_SORT_ORDER_INPUT
        xSql = xSql & ",CASE"
        xSql = xSql & " WHEN ISNULL(シフトデータ.[勤務区分], 2) = 2"
        xSql = xSql & " THEN 999999999"
        xSql = xSql & " ELSE 0 + "
        xSql = xSql & " CASE WHEN シフトデータ.[店舗CD] = シフトデータ.[所属店舗CD]"
        If apintBusho > 0 Then
            xSql = xSql & " AND シフトデータ.[部署CD] = シフトデータ.[所属部署CD]"
        End If
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 10000000"
        xSql = xSql & " END"
        xSql = xSql & " END AS ソートキー"
    Case P_CON_SORT_ORDER_BUSHO
        '店舗部署の場合のみ
        If (apintFlagManageBusho = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
            xSql = xSql & ",ISNULL(M_店舗部署設定.部署表示順,9999) AS 部署表示順"
        End If
        xSql = xSql & ",CONVERT(int, シフトデータ.[所属部署CD]) AS ソートキー"
    End Select
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS シフトデータ"
    xSql = xSql & " LEFT JOIN [M_社員]"
    xSql = xSql & " ON [M_社員].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = シフトデータ.[社員CD]"
    If apintSortOrder = P_CON_SORT_ORDER_PATTERN Then
        xSql = xSql & " LEFT JOIN [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
        xSql = xSql & " ON [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = シフトデータ.[企業CD]"
        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = CASE WHEN シフトデータ.[出勤時間] = ''"
        If xIsHoliday Then
            xSql = xSql & " THEN [M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD7]"
        Else
            xSql = xSql & " THEN [M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & (Weekday(apdateTargetKikanFrom) - 1) & "]"
        End If
        xSql = xSql & " ELSE シフトデータ.[ｼﾌﾄﾊﾟﾀｰﾝCD]"
        xSql = xSql & " END"
    End If
    '店舗部署の場合のみ
    If (apintSortOrder = P_CON_SORT_ORDER_BUSHO) and (apintFlagManageBusho = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
        xSql = xSql & " LEFT JOIN [M_店舗部署設定]"
        xSql = xSql & " ON  [M_社員].[企業CD] = [M_店舗部署設定].[企業CD]"
	    xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= ? THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)= M_店舗部署設定.店舗CD"
	    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '新店舗開始日:Varchar(10)    
        xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= ? THEN M_社員.新部署CD ELSE M_社員.部署CD END)= M_店舗部署設定.部署CD"
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '新店舗開始日:Varchar(10)   

    End If

    xSql = xSql & " WHERE シフトデータ.[年月日] = ?"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    If apintSortOrder <> P_CON_SORT_ORDER_BUSHO Then
        xSql = xSql & " AND シフトデータ.[店舗CD] = ?"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = シフトデータ.[作成日時]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = シフトデータ.[SESSIONID]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = シフトデータ.[サーバー名]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = シフトデータ.[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = シフトデータ.[年月日]"
    If apintSortOrder <> P_CON_SORT_ORDER_BUSHO Then
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD] = シフトデータ.[店舗CD]"
    End If
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[ｼﾌﾄ順] > シフトデータ.[ｼﾌﾄ順]"
    xSql = xSql & ")"
    xSql = xSql & ") AS ソート用データ"
    xSql = xSql & " ON ソート用データ.[作成日時] = シフト社員.[作成日時]"
    xSql = xSql & " AND ソート用データ.[SESSIONID] = シフト社員.[SESSIONID]"
    xSql = xSql & " AND ソート用データ.[サーバー名] = シフト社員.[サーバー名]"
    xSql = xSql & " AND ソート用データ.[企業CD] = シフト社員.[企業CD]"
    xSql = xSql & " AND ソート用データ.[社員CD] = シフト社員.[社員CD]"
    xSql = xSql & " WHERE シフト社員.[作成日時] = ?"
    xSql = xSql & " AND シフト社員.[SESSIONID] = ?"
    xSql = xSql & " AND シフト社員.[サーバー名] = ?"
    xSql = xSql & " AND シフト社員.[企業CD] = ?"
    xSql = xSql & " AND シフト社員.[年月日] = '9999/99/99'"
    xSql = xSql & " AND シフト社員.[ｼﾌﾄ順] = 0"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xSql = xSql & ") AS 社員単位データ"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = 社員単位データ.[作成日時]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = 社員単位データ.[SESSIONID]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = 社員単位データ.[サーバー名]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = 社員単位データ.[企業CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = 社員単位データ.[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    
    'UPDATE実行
     If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_SortOrder(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateWork_SortOrder = True
    
End Function


'******
'*----- [WE_人員配置F]のメンテナンス関数群
'******

Function afDelete_WE_JininHaichiF(ByVal vKigyoCd, ByVal vShainCd, ByVal vDate_F, ByVal vDate_T)
'************************************************************************
'*  関数名      : Function afDelete_WE_JininHaichiF
'*  機能概要    : [WE_人員配置F]の事前削除処理
'*  引数        : ByVal vKigyoCd : 企業CD（0は省略扱い）(IN)
'*              : ByVal vShainCd : 内部用社員CD（0は省略扱い）(IN)
'*              : ByVal vDate_F  : 年月日（""は省略扱い）(IN)
'*              : ByVal vDate_T  : 年月日（""は省略扱い）(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDelete_WE_JininHaichiF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_人員配置F]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    If vKigyoCd > 0 Then
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD:Numeric(8, 0)
    End If
    If vShainCd > 0 Then
        xSql = xSql & " AND [社員CD] = ?"
        Call xParameterList.AddNumeric(vShainCd, 9, 0)          '社員CD:Numeric(9, 0)
    End If
    If vDate_F <> "" Then
        xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(vDate_F, 10)             '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vDate_T, 10)             '年月日:Varchar(10)
    End If
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_WE_JininHaichiF(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDelete_WE_JininHaichiF = True
    
End Function

Function afInsert_WE_JininHaichiF(ByVal vKigyoCd, ByVal vShainCd, ByVal vDate_F, ByVal vDate_T)
'************************************************************************
'*  関数名      : Function afInsert_WE_JininHaichiF
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F] → [WE_人員配置F]
'*  引数        : ByVal vKigyoCd : 企業CD（0は省略扱い）(IN)
'*              : ByVal vShainCd : 表示用社員CD（0は省略扱い）(IN)
'*              : ByVal vDate_F  : 年月日（""は省略扱い）(IN)
'*              : ByVal vDate_T  : 年月日（""は省略扱い）(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_WE_JininHaichiF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_人員配置F] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名:Varchar(20)
    If vKigyoCd > 0 Then
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddNumeric(vKigyoCd, 8, 0)              '企業CD:Numeric(8, 0)
    End If
    If vShainCd > 0 Then
        xSql = xSql & " AND [表示用社員CD] = ?"
        Call xParameterList.AddNumeric(vShainCd, 8, 0)              '表示用社員CD:Numeric(8, 0)
    End If
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    If vDate_F <> "" Then
        Call xParameterList.AddVarchar(vDate_F, 10)                 '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vDate_T, 10)                 '年月日:Varchar(10)
    Else
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
        Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    End If
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_WE_JininHaichiF(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsert_WE_JininHaichiF = True
    
End Function


'******
'*----- [WE_勤怠F]のメンテナンス関数群
'******

Function afDelete_WE_KintaiF(ByVal vKigyoCd, ByVal vShainCd, ByVal vDate_F, ByVal vDate_T)
'************************************************************************
'*  関数名      : Function afDelete_WE_KintaiF
'*  機能概要    : [WE_勤怠F]の事前削除処理
'*  引数        : ByVal vKigyoCd : 企業CD（0は省略扱い）(IN)
'*              : ByVal vShainCd : 内部用社員CD（0は省略扱い）(IN)
'*              : ByVal vDate_F  : 年月日（""は省略扱い）(IN)
'*              : ByVal vDate_T  : 年月日（""は省略扱い）(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDelete_WE_KintaiF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_勤怠F]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    If vKigyoCd > 0 Then
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD:Numeric(8, 0)
    End If
    If vShainCd > 0 Then
        xSql = xSql & " AND [社員CD] = ?"
        Call xParameterList.AddNumeric(vShainCd, 9, 0)          '社員CD:Numeric(9, 0)
    End If
    If vDate_F <> "" Then
        xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(vDate_F, 10)             '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vDate_T, 10)             '年月日:Varchar(10)
    End If
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_WE_KintaiF(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDelete_WE_KintaiF = True
    
End Function

Function afInsert_WE_KintaiF(ByVal vKigyoCd, ByVal vShainCd, ByVal vDate_F, ByVal vDate_T)
'************************************************************************
'*  関数名      : Function afInsert_WE_KintaiF
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F] → [WE_勤怠F]
'*  引数        : ByVal vKigyoCd : 企業CD（0は省略扱い）(IN)
'*              : ByVal vShainCd : 表示用社員CD（0は省略扱い）(IN)
'*              : ByVal vDate_F  : 年月日（""は省略扱い）(IN)
'*              : ByVal vDate_T  : 年月日（""は省略扱い）(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'************************************************************************
    '[WE_ｼﾌﾄﾃﾞｰﾀ更新F]の検索結果項目INDEX
    Const CON_KIGYO   = 0   '企業CD
    Const CON_M_TENPO = 1   '所属店舗CD
    Const CON_M_BUSHO = 2   '所属部署CD
    Const CON_TENPO   = 3   '店舗CD
    Const CON_BUSHO   = 4   '部署CD
    Const CON_SHAIN   = 5   '社員CD
    Const CON_DATE    = 6   '年月日
    Const CON_KINMU   = 7   '勤務区分
    Const CON_SHUKKIN = 8   '出勤時間
    Const CON_TAIKIN  = 9   '退勤時間
    Const CON_COUNT   = 10  'ｼﾌﾄ件数
    Const CON_KIHON_H = 11  '基本勤務時間
    Const CON_PATTERN = 12  'ｼﾌﾄﾊﾟﾀｰﾝCD
    Const CON_E_PATTERN_CD = 13 'ｼﾌﾄﾊﾟﾀｰﾝCD(E_勤怠F)
    '[WE_勤怠F]登録用の項目INDEX
    Const CON_K_KIGYO = 0       '企業CD
    Const CON_K_SHAIN = 1       '社員CD
    Const CON_K_DATE  = 2       '年月日
    Const CON_K_TENPO = 3       '店舗CD
    Const CON_K_BUSHO = 4       '部署CD
    Const CON_K_KINMU = 5       '勤務区分
    Const CON_K_SHUKKIN = 6     '出勤時間
    Const CON_K_TAIKIN  = 7     '退勤時間
    Const CON_K_REST1_S = 8     '休憩1開始時間
    Const CON_K_REST1_E = 9     '休憩1終了時間
    Const CON_K_REST2_S = 10    '休憩2開始時間
    Const CON_K_REST2_E = 11    '休憩2終了時間
    Const CON_K_REST3_S = 12    '休憩3開始時間
    Const CON_K_REST3_E = 13    '休憩3終了時間
    Const CON_K_OUEN_FLG= 14    '応援ﾌﾗｸﾞ[0:勤怠 / 1:応援]
    Const CON_K_KIHON_H = 15    '基本勤務時間
    Const CON_K_PATTERN = 16    'ｼﾌﾄﾊﾟﾀｰﾝCD
    Const CON_K_MAX_IDX = 16
    
    Dim xData()         '[WE_ｼﾌﾄﾃﾞｰﾀ更新F]検索結果の配列
    Dim xKintaiData()   '[WE_勤怠F]登録用の配列
    Dim xBackShainCd    '前回社員CD
    Dim xBackDate       '前回年月日
    Dim xKintaiCount
    Dim xShainStartRow
    Dim xShainIdx
    Dim xShukkin        '出勤時間
    Dim xTaikin         '退勤時間
    Dim Rest1_Start     '休憩1開始時間
    Dim Rest1_End       '休憩1終了時間
    Dim Rest2_Start     '休憩2開始時間
    Dim Rest2_End       '休憩2終了時間
    Dim Rest3_Start     '休憩3開始時間
    Dim Rest3_End       '休憩3終了時間
    Dim xRestMaxFlg     '休憩時間ﾌﾗｸﾞ[True:休憩4つ以上 / False:休憩3つ以下]
    Dim xRoudouTime     '実労働時間
    Dim xAllRestTime    '全休憩時間
    Dim xZangyouTime    '残業時間
    Dim xPatternCd      'パターンCD
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xRow
    Dim xIdx
    
    afInsert_WE_KintaiF = False
    
    Set xParameterList = New ParameterList
    'SQL文([WE_ｼﾌﾄﾃﾞｰﾀ更新F]検索)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"                             '0
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[所属店舗CD]"                         '1
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[所属部署CD]"                         '2
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD]"                             '3
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[部署CD]"                             '4
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"                             '5
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"                             '6
    xSql = xSql & ",ISNULL([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[勤務区分], 2) AS 勤務区分"    '7
    xSql = xSql & ",ISNULL([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間], '') AS 出勤時間"   '8
    xSql = xSql & ",ISNULL([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[退勤時間], '') AS 退勤時間"   '9
    xSql = xSql & ",ISNULL(TMP出勤.シフト件数, 0) AS シフト件数"            '10
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日])"
    xSql = xSql & " THEN [M_社員].[基本勤務時間7]"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE DATEPART(weekday, [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日])"
    xSql = xSql & "  WHEN 1 THEN [M_社員].[基本勤務時間0]"
    xSql = xSql & "  WHEN 2 THEN [M_社員].[基本勤務時間1]"
    xSql = xSql & "  WHEN 3 THEN [M_社員].[基本勤務時間2]"
    xSql = xSql & "  WHEN 4 THEN [M_社員].[基本勤務時間3]"
    xSql = xSql & "  WHEN 5 THEN [M_社員].[基本勤務時間4]"
    xSql = xSql & "  WHEN 6 THEN [M_社員].[基本勤務時間5]"
    xSql = xSql & "  WHEN 7 THEN [M_社員].[基本勤務時間6]"
    xSql = xSql & "  END  "
    xSql = xSql & " END AS 基本勤務時間"                                    '11
    xSql = xSql & ",ISNULL([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[ｼﾌﾄﾊﾟﾀｰﾝCD], 0) AS ｼﾌﾄﾊﾟﾀｰﾝCD"'12
    xSql = xSql & ",ISNULL([E_勤怠F].[ｼﾌﾄﾊﾟﾀｰﾝCD], 0) AS 勤怠ｼﾌﾄﾊﾟﾀｰﾝCD"    '13
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [E_勤怠F] WITH(NOLOCK)"
    xSql = xSql & " ON [E_勤怠F].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [E_勤怠F].[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND [E_勤怠F].[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [作成日時],[SESSIONID],[サーバー名],[企業CD],[社員CD],[年月日],COUNT([社員CD]) AS シフト件数"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    If vKigyoCd > 0 Then
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD:Numeric(8, 0)
    End If
    If vShainCd > 0 Then
        xSql = xSql & " AND [表示用社員CD] = ?"
        Call xParameterList.AddNumeric(vShainCd, 8, 0)          '表示用社員CD:Numeric(8, 0)
    End If
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    If vDate_F <> "" Then
        Call xParameterList.AddVarchar(vDate_F, 10)                 '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vDate_T, 10)                 '年月日:Varchar(10)
    Else
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
        Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    End If
    xSql = xSql & " AND ISNULL([出勤時間],'') <> ''"
    xSql = xSql & " GROUP BY [作成日時],[SESSIONID],[サーバー名],[企業CD],[社員CD],[年月日]"
    xSql = xSql & ") AS TMP出勤"
    xSql = xSql & " ON TMP出勤.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & " AND TMP出勤.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & " AND TMP出勤.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & " AND TMP出勤.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND TMP出勤.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND TMP出勤.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " LEFT JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] WITH(NOLOCK)"
    xSql = xSql & " ON [VM_店舗別勤怠設定].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    If vKigyoCd > 0 Then
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = ?"
        Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD:Numeric(8, 0)
    End If
    If vShainCd > 0 Then
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[表示用社員CD] = ?"
        Call xParameterList.AddNumeric(vShainCd, 8, 0)          '表示用社員CD:Numeric(8, 0)
    End If
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    If vDate_F <> "" Then
        Call xParameterList.AddVarchar(vDate_F, 10)                 '年月日:Varchar(10)
        Call xParameterList.AddVarchar(vDate_T, 10)                 '年月日:Varchar(10)
    Else
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
        Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN ISNULL([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間],'') = ''"
    xSql = xSql & " THEN ''"
    xSql = xSql & " WHEN [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間] < [VM_店舗別勤怠設定].[開始時間]"
    xSql = xSql & " THEN CONVERT(varchar, CONVERT(int,LEFT([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間], 2)) + 24) + RIGHT([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間], 3)"
    xSql = xSql & " ELSE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間]"
    xSql = xSql & " END"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCount, xData, "afInsert_WE_KintaiF(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        afInsert_WE_KintaiF = True
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
    '●●登録用データ配列のセット●●
    xBackShainCd = 0
    xBackDate    = ""
    xKintaiCount = 0
    For xIdx = 0 To Ubound(xData, 2)
        If CLng(xData(CON_SHAIN,xIdx)) <> xBackShainCd Or CStr(xData(CON_DATE,xIdx)) <> xBackDate Then
            'キーブレーク
            xKintaiCount   = 0
            xShainStartRow = cfArrayCount(xKintaiData,2)
            xShukkin       = ""
            xTaikin        = ""
            Rest1_Start    = ""
            Rest1_End      = ""
            Rest2_Start    = ""
            Rest2_End      = ""
            Rest3_Start    = ""
            Rest3_End      = ""
            xPatternCd     = xData(CON_E_PATTERN_CD,xIdx)
            xRestMaxFlg    = False
        End If
        
        If CStr(xData(CON_SHUKKIN,xIdx)) <> "" Then
            '** 出勤している **
            '①カウントセット
            xKintaiCount = xKintaiCount + 1
            '②出勤時間のセット
            If CLng(xKintaiCount) = 1 Then
                xShukkin = xData(CON_SHUKKIN,xIdx)
            End If
            '③休憩時間のセット
            If xKintaiCount > 1 Then
                'シフト件数が2件以上
                If CStr(xData(CON_TAIKIN,xIdx-1)) = CStr(xData(CON_SHUKKIN,xIdx)) Then
                    '前回退勤時間 = 今回出勤時間
                    '休憩無し
                Else
                    '前回退勤時間 <> 今回出勤時間
                    '休憩有り
                    If CStr(Rest1_Start) = "" Then
                        '休憩1のセット
                        Rest1_Start = xData(CON_TAIKIN,xIdx-1)
                        Rest1_End   = xData(CON_SHUKKIN,xIdx)
                    Else
                        If CStr(Rest2_Start) = "" Then
                            '休憩2のセット
                            Rest2_Start = xData(CON_TAIKIN,xIdx-1)
                            Rest2_End   = xData(CON_SHUKKIN,xIdx)
                        Else
                            If CStr(Rest3_Start) = "" Then
                                '休憩3のセット
                                Rest3_Start = xData(CON_TAIKIN,xIdx-1)
                                Rest3_End   = xData(CON_SHUKKIN,xIdx)
                            Else
                                '休憩が4以上
                                xRestMaxFlg = True
                            End If
                        End If
                    End If
                End If
            End If
            If CLng(xData(CON_M_TENPO,xIdx)) = CLng(xData(CON_TENPO,xIdx)) And CLng(xData(CON_M_BUSHO,xIdx)) = CLng(xData(CON_BUSHO,xIdx)) Then
                xPatternCd = xData(CON_PATTERN,xIdx)  'ｼﾌﾄﾊﾟﾀｰﾝCD
            End If
            '④退勤時間のセット
            If CLng(xData(CON_COUNT,xIdx)) = xKintaiCount Then
                xTaikin = xData(CON_TAIKIN,xIdx)
            End If
            '⑤応援データは無視
            '⑥勤怠データのセット
            If CStr(xShukkin) <> "" And CStr(xTaikin) <> "" Then
                xRow = cfArrayCount(xKintaiData,2)
                ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
                xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)    '企業CD
                xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)    '社員CD
                xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)     '年月日
                xKintaiData(CON_K_TENPO,xRow)    = xData(CON_M_TENPO,xIdx)  '所属店舗CD
                xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_M_BUSHO,xIdx)  '所属部署CD
                xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)    '勤務区分
                xKintaiData(CON_K_SHUKKIN,xRow)  = xShukkin     '出勤時間
                xKintaiData(CON_K_TAIKIN,xRow)   = xTaikin      '退勤時間
                xKintaiData(CON_K_REST1_S,xRow)  = Rest1_Start  '休憩1開始時間
                xKintaiData(CON_K_REST1_E,xRow)  = Rest1_End    '休憩1終了時間
                xKintaiData(CON_K_REST2_S,xRow)  = Rest2_Start  '休憩2開始時間
                xKintaiData(CON_K_REST2_E,xRow)  = Rest2_End    '休憩2終了時間
                xKintaiData(CON_K_REST3_S,xRow)  = Rest3_Start  '休憩3開始時間
                xKintaiData(CON_K_REST3_E,xRow)  = Rest3_End    '休憩3終了時間
                xKintaiData(CON_K_OUEN_FLG,xRow) = "0"          '応援ﾌﾗｸﾞ
                xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)  '基本勤務時間
                xKintaiData(CON_K_PATTERN,xRow)  = xPatternCd   'ｼﾌﾄﾊﾟﾀｰﾝCD
                If xRestMaxFlg = True Then
                    '休憩が4回以上ある場合、該当社員の勤怠・応援データの勤務区分を2[公休]にする（※レコードを登録しないため）
                    For xShainIdx = xShainStartRow To cfArrayCount(xKintaiData,2) - 1
                        xKintaiData(CON_K_KINMU,xShainIdx) = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY
                    Next
                End If
            End If
        Else
            '** 出勤していない **
            If CLng(xData(CON_COUNT,xIdx)) = 0 Then
                'シフト件数が0件のみデータ作成(※件数が1件以上の場合は、出勤データにまとめられている)
                xRow = cfArrayCount(xKintaiData,2)
                ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
                xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)    '企業CD
                xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)    '社員CD
                xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)     '年月日
                xKintaiData(CON_K_TENPO,xRow)    = xData(CON_M_TENPO,xIdx)  '所属店舗CD
                xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_M_BUSHO,xIdx)  '所属部署CD
                xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)    '勤務区分
                xKintaiData(CON_K_PATTERN,xRow)  = xData(CON_PATTERN,xIdx)  'ｼﾌﾄﾊﾟﾀｰﾝCD
                xKintaiData(CON_K_SHUKKIN,xRow)  = ""   '出勤時間
                xKintaiData(CON_K_TAIKIN,xRow)   = ""   '退勤時間
                xKintaiData(CON_K_REST1_S,xRow)  = ""   '休憩1開始時間
                xKintaiData(CON_K_REST1_E,xRow)  = ""   '休憩1終了時間
                xKintaiData(CON_K_REST2_S,xRow)  = ""   '休憩2開始時間
                xKintaiData(CON_K_REST2_E,xRow)  = ""   '休憩2終了時間
                xKintaiData(CON_K_REST3_S,xRow)  = ""   '休憩3開始時間
                xKintaiData(CON_K_REST3_E,xRow)  = ""   '休憩3終了時間
                xKintaiData(CON_K_OUEN_FLG,xRow) = "0"  '応援ﾌﾗｸﾞ
                xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)  '基本勤務時間
            End If
        End If
        
        xBackShainCd = CLng(xData(CON_SHAIN,xIdx))
        xBackDate    = CStr(xData(CON_DATE,xIdx))
    Next
    
    '●●データ登録●●
    xBackShainCd = 0
    xBackDate    = ""
    For xIdx = 0 To cfArrayCount(xKintaiData,2) - 1
        If CLng(xKintaiData(CON_K_KINMU,xIdx)) <> P_CON_WORK_KUBUN_PUBLIC_HOLIDAY And CLng(xKintaiData(CON_K_OUEN_FLG,xIdx)) = 0 Then
            '勤務区分 = 2 (公休)は登録しない
            
            '★★全休憩時間と実労働時間を算出★★
            '  全休憩時間
            xAllRestTime = 0
            xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST1_S,xIdx), xKintaiData(CON_K_REST1_E,xIdx))
            xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST2_S,xIdx), xKintaiData(CON_K_REST2_E,xIdx))
            xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST3_S,xIdx), xKintaiData(CON_K_REST3_E,xIdx))
            '  実労働時間
            xRoudouTime = 0
            xRoudouTime = xRoudouTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_SHUKKIN,xIdx), xKintaiData(CON_K_TAIKIN,xIdx))
            If xAllRestTime = 0 And xRoudouTime = 24 Then
                '24時間勤務で休憩が無い場合、実労働時間は0とする
                xRoudouTime = 0
            Else
                '勤務時間から全休憩時間を引く
                xRoudouTime = xRoudouTime - xAllRestTime
            End If
            '  残業時間
            xZangyouTime = xRoudouTime - xKintaiData(CON_K_KIHON_H,xIdx)
            If xZangyouTime < 0 Then
                xZangyouTime = 0
            End If
            
            xParameterList.Clear()
            'SQL文([WE_勤怠F]登録)
            xSql = ""
            xSql = xSql & "INSERT INTO [WE_勤怠F] "
            xSql = xSql & "([SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[社員CD]"
            xSql = xSql & ",[年月日]"
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部署CD]"
            xSql = xSql & ",[勤務区分]"
            xSql = xSql & ",[出勤時間]"
            xSql = xSql & ",[退勤時間]"
            xSql = xSql & ",[休憩1開始時間]"
            xSql = xSql & ",[休憩1終了時間]"
            xSql = xSql & ",[休憩2開始時間]"
            xSql = xSql & ",[休憩2終了時間]"
            xSql = xSql & ",[休憩3開始時間]"
            xSql = xSql & ",[休憩3終了時間]"
            xSql = xSql & ",[実労働時間]"
            xSql = xSql & ",[全休憩時間]"
            xSql = xSql & ",[残業時間]"
            xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
            xSql = xSql & ")"
            xSql = xSql & " VALUES "
            xSql = xSql & "(?"
            Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(xKintaiData(CON_K_KIGYO,xIdx), 8, 0) '企業CD:Numeric(8, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(xKintaiData(CON_K_SHAIN,xIdx), 9, 0) '社員CD:Numeric(9, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_DATE,xIdx), 10)   '年月日:Varchar(10)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(xKintaiData(CON_K_TENPO,xIdx), 4, 0) '店舗CD:Numeric(4, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(xKintaiData(CON_K_BUSHO,xIdx), 4, 0) '部署CD:Numeric(4, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(xKintaiData(CON_K_KINMU,xIdx), 2, 0) '勤務区分:Numeric(2, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_SHUKKIN,xIdx), 5)  '出勤時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_TAIKIN,xIdx), 5)   '退勤時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_REST1_S,xIdx), 5)  '休憩1開始時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_REST1_E,xIdx), 5)  '休憩1終了時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_REST2_S,xIdx), 5)  '休憩2開始時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_REST2_E,xIdx), 5)  '休憩2終了時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_REST3_S,xIdx), 5)  '休憩3開始時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(xKintaiData(CON_K_REST3_E,xIdx), 5)  '休憩3終了時間:Varchar(5)
            xSql = xSql & ",?"
            Call xParameterList.AddMoney(xRoudouTime)                           '実労働時間:Money
            xSql = xSql & ",?"
            Call xParameterList.AddMoney(xAllRestTime)                          '全休憩時間:Money
            xSql = xSql & ",?"
            Call xParameterList.AddMoney(xZangyouTime)                          '残業時間:Money
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(xKintaiData(CON_K_PATTERN,xIdx), 5, 0)   'ｼﾌﾄﾊﾟﾀｰﾝCD:Numeric(5, 0)
            xSql = xSql & ")"
            
            'INSERT実行
            If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_WE_KintaiF(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
                apintResultCode = G_CON_RESULT_CODE_NG
                Set xParameterList = Nothing
                Exit Function
            End If
        End If
        xBackShainCd = CLng(xKintaiData(CON_K_SHAIN,xIdx))
        xBackDate    = CStr(xKintaiData(CON_K_DATE,xIdx))
    Next
    Set xParameterList = Nothing
    
    afInsert_WE_KintaiF = True
    
End Function

Function afDelete_WE_GekkyuJinkenhiF()
'************************************************************************
'*  関数名      : Function afDelete_WE_GekkyuJinkenhiF
'*  機能概要    : [WE_月給人件費F]の事前削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDelete_WE_GekkyuJinkenhiF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_月給人件費F]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    'xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    'Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_WE_GekkyuJinkenhiF(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDelete_WE_GekkyuJinkenhiF = True
    
End Function

Function afInsert_WE_GekkyuJinkenhiF()
'************************************************************************
'*  関数名      : Function afInsert_WE_GekkyuJinkenhiF
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F] → [WE_月給人件費F]
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・バグ修正 by 吉村
'*              : Rev 23.4.6  V2A9-616 期間シフト入力の社員シフト人件費修正対応(help-9199) by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_WE_GekkyuJinkenhiF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_月給人件費F] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月]"
    xSql = xSql & ",[月度開始日]"
    xSql = xSql & ",[月度終了日]"
    xSql = xSql & ",[日数]"
    xSql = xSql & ",[月給人件費]"
    xSql = xSql & ",[日割人件費]"
    xSql = xSql & ",[月末人件費]"
    xSql = xSql & ",[実績月末日]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    xSql = xSql & ",ワーク.[企業CD]"
    xSql = xSql & ",ワーク.[社員CD]"
    xSql = xSql & ",ワーク.年月"
    xSql = xSql & ",ワーク.月度開始日"
    xSql = xSql & ",ワーク.月度終了日"
    xSql = xSql & ",ワーク.日数"
    xSql = xSql & ",ワーク.月給人件費"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN (ワーク.月給計上 = 1 OR ワーク.実績月末日 = '') THEN 0"
    xSql = xSql & " ELSE ROUND(ワーク.月給人件費 / ワーク.日数, 0)"
    xSql = xSql & " END AS 日割人件費"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN (ワーク.月給計上 = 0 AND ワーク.実績月末日 = '') THEN 0"
    xSql = xSql & " WHEN ワーク.月給計上 = 1 THEN 月給人件費"
    xSql = xSql & " ELSE 月給人件費 - (ROUND(ワーク.月給人件費 / ワーク.日数, 0) * (ワーク.日数 - 1))"
    xSql = xSql & " END AS 月末人件費"
    xSql = xSql & ",CASE WHEN ワーク.月給計上 = 1"
    xSql = xSql & " THEN CASE WHEN 実績月末日 = '' THEN '9999/99/99' ELSE 実績月末日 END"
    xSql = xSql & " ELSE ワーク.月度終了日"
    xSql = xSql & " END AS 実績月末日"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " シフトデータワーク.[企業CD]"
    xSql = xSql & ",シフトデータワーク.[社員CD]"
    xSql = xSql & ",シフトデータワーク.年月"
    xSql = xSql & ",CASE WHEN シフトデータワーク.勤務区分最終日 > シフトデータワーク.人員配置最終日"
    xSql = xSql & " THEN シフトデータワーク.勤務区分最終日"
    xSql = xSql & " ELSE シフトデータワーク.人員配置最終日"
    xSql = xSql & " END AS [実績月末日]"
    xSql = xSql & ",LEFT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10) AS 月度開始日"
    xSql = xSql & ",RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10) AS 月度終了日"
    xSql = xSql & ",DATEDIFF(day, LEFT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10), RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10)) + 1 AS 日数"
    xSql = xSql & ",シフトデータワーク.月給人件費"
    xSql = xSql & ",シフトデータワーク.月給計上"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_新店舗.[締日], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_新店舗.[締日PA], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_店舗.[締日], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_店舗.[締日PA], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " END AS 年月"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_新店舗.[締日]"
    xSql = xSql & "  ELSE WK_勤怠設定_新店舗.[締日PA]"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_店舗.[締日]"
    xSql = xSql & "  ELSE WK_勤怠設定_店舗.[締日PA]"
    xSql = xSql & "  END"
    xSql = xSql & " END AS 締日"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞ]"
    xSql = xSql & "  ELSE WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞPA]"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_店舗.[月度ﾌﾗｸﾞ]"
    xSql = xSql & "  ELSE WK_勤怠設定_店舗.[月度ﾌﾗｸﾞPA]"
    xSql = xSql & "  END"
    xSql = xSql & " END AS 月度ﾌﾗｸﾞ"
    xSql = xSql & ",CASE WHEN [M_社員].[新単価開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN [M_社員].[新月給]"
    xSql = xSql & " ELSE [M_社員].[月給]"
    xSql = xSql & " END AS 月給人件費"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN WK_勤怠設定_新店舗.[月給計上]"
    xSql = xSql & " ELSE WK_勤怠設定_店舗.[月給計上]"
    xSql = xSql & " END AS 月給計上"
    xSql = xSql & ",MAX(CASE WHEN ISNULL([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[勤務区分] ,2) = 2 THEN '' ELSE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] END) AS 勤務区分最終日"
    xSql = xSql & ",MAX(ISNULL([E_人員配置F].[年月日] , '')) AS 人員配置最終日"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " LEFT JOIN [M_社員]"
    xSql = xSql & " ON [M_社員].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] AS WK_勤怠設定_店舗"
    xSql = xSql & " ON WK_勤怠設定_店舗.[企業CD] = [M_社員].[企業CD]"
    xSql = xSql & " AND WK_勤怠設定_店舗.[店舗CD] = [M_社員].[店舗CD]"
    xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] AS WK_勤怠設定_新店舗"
    xSql = xSql & " ON WK_勤怠設定_新店舗.[企業CD] = [M_社員].[企業CD]"
    xSql = xSql & " AND WK_勤怠設定_新店舗.[店舗CD] = [M_社員].[新店舗CD]"
    xSql = xSql & " LEFT JOIN [E_人員配置F]"
    xSql = xSql & " ON [E_人員配置F].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [E_人員配置F].[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND CASE WHEN [M_社員].[新店舗開始日] <= [E_人員配置F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([E_人員配置F].[年月日], WK_勤怠設定_新店舗.[締日], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([E_人員配置F].[年月日], WK_勤怠設定_新店舗.[締日PA], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([E_人員配置F].[年月日], WK_勤怠設定_店舗.[締日], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([E_人員配置F].[年月日], WK_勤怠設定_店舗.[締日PA], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " END"
    xSql = xSql & " ="
    xSql = xSql & " CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_新店舗.[締日], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_新店舗.[締日PA], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_店舗.[締日], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_店舗.[締日PA], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " END"
    xSql = xSql & " AND NOT (    E_人員配置F.年月日 >= '" & apdateTargetKikanFrom & "'"
    xSql = xSql & "          AND E_人員配置F.年月日 <= '" & apdateTargetKikanTo & "') "
    xSql = xSql & " AND [E_人員配置F].[勤務区分] <> 2 "
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [M_社員].[給与区分] = 0"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_新店舗.[締日], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_新店舗.[締日PA], WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_店舗.[締日], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞ])"
    xSql = xSql & "  ELSE dbo.fn_GetGetsudo([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日], WK_勤怠設定_店舗.[締日PA], WK_勤怠設定_店舗.[月度ﾌﾗｸﾞPA])"
    xSql = xSql & "  END"
    xSql = xSql & " END"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_新店舗.[締日]"
    xSql = xSql & "  ELSE WK_勤怠設定_新店舗.[締日PA]"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_店舗.[締日]"
    xSql = xSql & "  ELSE WK_勤怠設定_店舗.[締日PA]"
    xSql = xSql & "  END"
    xSql = xSql & " END"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞ]"
    xSql = xSql & "  ELSE WK_勤怠設定_新店舗.[月度ﾌﾗｸﾞPA]"
    xSql = xSql & "  END"
    xSql = xSql & " ELSE"
    xSql = xSql & "  CASE WHEN [M_社員].[社員区分] = 0"
    xSql = xSql & "  THEN WK_勤怠設定_店舗.[月度ﾌﾗｸﾞ]"
    xSql = xSql & "  ELSE WK_勤怠設定_店舗.[月度ﾌﾗｸﾞPA]"
    xSql = xSql & "  END"
    xSql = xSql & " END"
    xSql = xSql & ",CASE WHEN [M_社員].[新単価開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN [M_社員].[新月給]"
    xSql = xSql & " ELSE [M_社員].[月給]"
    xSql = xSql & " END"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " THEN WK_勤怠設定_新店舗.[月給計上]"
    xSql = xSql & " ELSE WK_勤怠設定_店舗.[月給計上]"
    xSql = xSql & " END"
    xSql = xSql & ") AS シフトデータワーク"
    xSql = xSql & ") AS ワーク"
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_WE_GekkyuJinkenhiF(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsert_WE_GekkyuJinkenhiF = True
    
End Function





'******
'*----- データ取得系関数群
'******

Function afGetPatternList(ByRef rListCnt, ByRef rListTbl)
'************************************************************************
'*  関数名      : Function afGetPatternList
'*  機能概要    : パターンリストを取得
'*  引数        : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByRef rListTbl：リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetPatternList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    '・店舗単位設定
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
    xSql = xSql & ",[開始時刻]"
    xSql = xSql & ",[終了時刻]"
    xSql = xSql & ",ISNULL([休憩開始時刻1], '') AS 休憩開始時刻1"
    xSql = xSql & ",ISNULL([休憩終了時刻1], '') AS 休憩終了時刻1"
    xSql = xSql & ",ISNULL([休憩開始時刻2], '') AS 休憩開始時刻2"
    xSql = xSql & ",ISNULL([休憩終了時刻2], '') AS 休憩終了時刻2"
    xSql = xSql & ",ISNULL([休憩開始時刻3], '') AS 休憩開始時刻3"
    xSql = xSql & ",ISNULL([休憩終了時刻3], '') AS 休憩終了時刻3"
    xSql = xSql & ",[表示制御区分]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [表示制御区分] = 0"
    xSql = xSql & ")"
    xSql = xSql & " AND [表示制御区分] = 0"
    '…UNION…
    xSql = xSql & " "
    xSql = xSql & "UNION ALL"
    xSql = xSql & " "
    '・業態単位設定
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
    xSql = xSql & ",[開始時刻]"
    xSql = xSql & ",[終了時刻]"
    xSql = xSql & ",ISNULL([休憩開始時刻1], '') AS 休憩開始時刻1"
    xSql = xSql & ",ISNULL([休憩終了時刻1], '') AS 休憩終了時刻1"
    xSql = xSql & ",ISNULL([休憩開始時刻2], '') AS 休憩開始時刻2"
    xSql = xSql & ",ISNULL([休憩終了時刻2], '') AS 休憩終了時刻2"
    xSql = xSql & ",ISNULL([休憩開始時刻3], '') AS 休憩開始時刻3"
    xSql = xSql & ",ISNULL([休憩終了時刻3], '') AS 休憩終了時刻3"
    xSql = xSql & ",[表示制御区分]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = (SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ?)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [店舗CD] = 0"
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = (SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ?)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [店舗CD] = 0"
    xSql = xSql & " AND [表示制御区分] = 0"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [表示制御区分] = 0"
    xSql = xSql & ")"
    xSql = xSql & " AND [表示制御区分] = 0"
   '…UNION…
    xSql = xSql & " "
    xSql = xSql & "UNION ALL"
    xSql = xSql & " "
    '・企業単位設定
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
    xSql = xSql & ",[開始時刻]"
    xSql = xSql & ",[終了時刻]"
    xSql = xSql & ",ISNULL([休憩開始時刻1], '') AS 休憩開始時刻1"
    xSql = xSql & ",ISNULL([休憩終了時刻1], '') AS 休憩終了時刻1"
    xSql = xSql & ",ISNULL([休憩開始時刻2], '') AS 休憩開始時刻2"
    xSql = xSql & ",ISNULL([休憩終了時刻2], '') AS 休憩終了時刻2"
    xSql = xSql & ",ISNULL([休憩開始時刻3], '') AS 休憩開始時刻3"
    xSql = xSql & ",ISNULL([休憩終了時刻3], '') AS 休憩終了時刻3"
    xSql = xSql & ",[表示制御区分]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = 0"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = (SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ?)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [店舗CD] = 0"
    xSql = xSql & " AND [表示制御区分] = 0"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [表示制御区分] = 0"
    xSql = xSql & ")"
    xSql = xSql & " AND [表示制御区分] = 0"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [表示順]"
    xSql = xSql & ",[開始時刻]"
    xSql = xSql & ",[終了時刻]"
    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetPatternList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetPatternList(meisai_search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetPatternList = True
    
End Function

Function afGetDateList(ByRef rListCnt, ByRef rListTbl)
'************************************************************************
'*  関数名      : Function afGetDateList
'*  機能概要    : 年月日データリストを取得
'*  引数        : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByRef rListTbl：リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetDateList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [年月日]"
    xSql = xSql & ",CASE WHEN EXISTS "
    xSql = xSql & "(SELECT * FROM [M_祝祭日] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_祝祭日].[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & ") THEN 7 ELSE DATEPART(weekday, [年月日]) - 1 END AS Weekday"
    xSql = xSql & " FROM [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " WHERE [年月日] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [年月日]"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetDateList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetDateList(meisai_search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetDateList = True
    
End Function


Function afGetJugyoinColumnList(ByRef rListCnt, ByRef rListTbl)
'************************************************************************
'*  関数名      : Function afGetJugyoinColumnList
'*  機能概要    : 従業員表示項目リストを取得
'*  引数        : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByRef rListTbl：リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetJugyoinColumnList = True
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 標準項目設定.[項目CD]"
    xSql = xSql & " FROM [M_ｼﾌﾄ入力項目設定] AS 標準項目設定"
    xSql = xSql & " LEFT JOIN [M_ｼﾌﾄ入力項目設定] AS 企業項目設定"
    xSql = xSql & " ON 企業項目設定.[項目CD] = 標準項目設定.[項目CD]"
    xSql = xSql & " AND 企業項目設定.[企業CD] = ?"
    xSql = xSql & " WHERE 標準項目設定.[企業CD] = 0"
    xSql = xSql & " AND (ISNULL(企業項目設定.[表示順], 標準項目設定.[表示順]) > 0 OR 標準項目設定.[項目CD] IN (20, 55))"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " ISNULL(企業項目設定.[表示順], 標準項目設定.[表示順])"
    xSql = xSql & ", 標準項目設定.[項目CD]"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetJugyoinColumnList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetJugyoinColumnList(meisai_search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetJugyoinColumnList = True
    
End Function


Function afGetJugyoinList(ByRef rListCnt, ByRef rListTbl)
'************************************************************************
'*  関数名      : Function afGetJugyoinList
'*  機能概要    : 従業員リストを取得
'*  引数        : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByRef rListTbl：リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetJugyoinList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[表示用社員CD]"   '0
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[氏名]"           '1
    xSql = xSql & ",CASE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員区分]"
    xSql = xSql & " WHEN 0 THEN '社'"
    xSql = xSql & " WHEN 1 THEN 'Ｐ'"
    xSql = xSql & " WHEN 2 THEN 'Ａ'"
    xSql = xSql & " END AS 社員区分名"                  '2
    xSql = xSql & ",CASE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & " WHEN 1 THEN '○'"
    xSql = xSql & " ELSE ''"
    xSql = xSql & " END AS 年少者"                      '3
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[管理区分名称1]"  '4
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[管理区分名称2]"  '5
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[管理区分名称3]"  '6
    xSql = xSql & ",CASE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[ﾗﾝｸ]"
    xSql = xSql & " WHEN 0 THEN 'Ａ'"
    xSql = xSql & " WHEN 1 THEN 'Ｂ'"
    xSql = xSql & " WHEN 2 THEN 'Ｃ'"
    xSql = xSql & " END AS ﾗﾝｸ"                         '7
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[評価]"           '8
    xSql = xSql & ",ISNULL(シフトデータ集計.労働時間計,0) AS 労働時間"  '9
    xSql = xSql & ",CASE WHEN シフトデータ集計.集計社員CD IS NOT NULL"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END AS 応援フラグ"          '10
    '11～20：日曜日
    xSql = xSql & ",[M_社員].[出勤区分0]"       '11
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD0]" '12
    xSql = xSql & ",[M_社員].[出勤時間開始0]"   '13
    xSql = xSql & ",[M_社員].[出勤時間終了0]"   '14
    xSql = xSql & ",[M_社員].[休憩開始時間0]"   '15
    xSql = xSql & ",[M_社員].[休憩終了時間0]"   '16
    xSql = xSql & ",[M_社員].[休憩開始時間0_2]" '17
    xSql = xSql & ",[M_社員].[休憩終了時間0_2]" '18
    xSql = xSql & ",[M_社員].[休憩開始時間0_3]" '19
    xSql = xSql & ",[M_社員].[休憩終了時間0_3]" '20
    '15～24：月曜日
    xSql = xSql & ",[M_社員].[出勤区分1]"       '21
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD1]" '22
    xSql = xSql & ",[M_社員].[出勤時間開始1]"   '23
    xSql = xSql & ",[M_社員].[出勤時間終了1]"   '24
    xSql = xSql & ",[M_社員].[休憩開始時間1]"   '25
    xSql = xSql & ",[M_社員].[休憩終了時間1]"   '26
    xSql = xSql & ",[M_社員].[休憩開始時間1_2]" '27
    xSql = xSql & ",[M_社員].[休憩終了時間1_2]" '28
    xSql = xSql & ",[M_社員].[休憩開始時間1_3]" '29
    xSql = xSql & ",[M_社員].[休憩終了時間1_3]" '30
    '25～34：火曜日
    xSql = xSql & ",[M_社員].[出勤区分2]"       '31
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD2]" '32
    xSql = xSql & ",[M_社員].[出勤時間開始2]"   '33
    xSql = xSql & ",[M_社員].[出勤時間終了2]"   '34
    xSql = xSql & ",[M_社員].[休憩開始時間2]"   '35
    xSql = xSql & ",[M_社員].[休憩終了時間2]"   '36
    xSql = xSql & ",[M_社員].[休憩開始時間2_2]" '37
    xSql = xSql & ",[M_社員].[休憩終了時間2_2]" '38
    xSql = xSql & ",[M_社員].[休憩開始時間2_3]" '39
    xSql = xSql & ",[M_社員].[休憩終了時間2_3]" '40
    '35～44：水曜日
    xSql = xSql & ",[M_社員].[出勤区分3]"       '41
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD3]" '42
    xSql = xSql & ",[M_社員].[出勤時間開始3]"   '43
    xSql = xSql & ",[M_社員].[出勤時間終了3]"   '44
    xSql = xSql & ",[M_社員].[休憩開始時間3]"   '45
    xSql = xSql & ",[M_社員].[休憩終了時間3]"   '46
    xSql = xSql & ",[M_社員].[休憩開始時間3_2]" '47
    xSql = xSql & ",[M_社員].[休憩終了時間3_2]" '48
    xSql = xSql & ",[M_社員].[休憩開始時間3_3]" '49
    xSql = xSql & ",[M_社員].[休憩終了時間3_3]" '50
    '45～54：木曜日
    xSql = xSql & ",[M_社員].[出勤区分4]"       '51
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD4]" '52
    xSql = xSql & ",[M_社員].[出勤時間開始4]"   '53
    xSql = xSql & ",[M_社員].[出勤時間終了4]"   '54
    xSql = xSql & ",[M_社員].[休憩開始時間4]"   '55
    xSql = xSql & ",[M_社員].[休憩終了時間4]"   '56
    xSql = xSql & ",[M_社員].[休憩開始時間4_2]" '57
    xSql = xSql & ",[M_社員].[休憩終了時間4_2]" '58
    xSql = xSql & ",[M_社員].[休憩開始時間4_3]" '59
    xSql = xSql & ",[M_社員].[休憩終了時間4_3]" '60
    '55～64：金曜日
    xSql = xSql & ",[M_社員].[出勤区分5]"       '61
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD5]" '62
    xSql = xSql & ",[M_社員].[出勤時間開始5]"   '63
    xSql = xSql & ",[M_社員].[出勤時間終了5]"   '64
    xSql = xSql & ",[M_社員].[休憩開始時間5]"   '65
    xSql = xSql & ",[M_社員].[休憩終了時間5]"   '66
    xSql = xSql & ",[M_社員].[休憩開始時間5_2]" '67
    xSql = xSql & ",[M_社員].[休憩終了時間5_2]" '68
    xSql = xSql & ",[M_社員].[休憩開始時間5_3]" '69
    xSql = xSql & ",[M_社員].[休憩終了時間5_3]" '70
    '65～74：土曜日
    xSql = xSql & ",[M_社員].[出勤区分6]"       '71
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD6]" '72
    xSql = xSql & ",[M_社員].[出勤時間開始6]"   '73
    xSql = xSql & ",[M_社員].[出勤時間終了6]"   '74
    xSql = xSql & ",[M_社員].[休憩開始時間6]"   '75
    xSql = xSql & ",[M_社員].[休憩終了時間6]"   '76
    xSql = xSql & ",[M_社員].[休憩開始時間6_2]" '77
    xSql = xSql & ",[M_社員].[休憩終了時間6_2]" '78
    xSql = xSql & ",[M_社員].[休憩開始時間6_3]" '79
    xSql = xSql & ",[M_社員].[休憩終了時間6_3]" '80
    '75～84：祝祭日
    xSql = xSql & ",[M_社員].[出勤区分7]"       '81
    xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD7]" '82
    xSql = xSql & ",[M_社員].[出勤時間開始7]"   '83
    xSql = xSql & ",[M_社員].[出勤時間終了7]"   '84
    xSql = xSql & ",[M_社員].[休憩開始時間7]"   '85
    xSql = xSql & ",[M_社員].[休憩終了時間7]"   '86
    xSql = xSql & ",[M_社員].[休憩開始時間7_2]" '87
    xSql = xSql & ",[M_社員].[休憩終了時間7_2]" '88
    xSql = xSql & ",[M_社員].[休憩開始時間7_3]" '89
    xSql = xSql & ",[M_社員].[休憩終了時間7_3]" '90
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [社員CD] AS 集計社員CD"
    xSql = xSql & ",[店舗CD]"
    If apintBusho > 0 Then
        xSql = xSql & ",[部署CD]"
    End If
    xSql = xSql & ",SUM([労働時間]) AS 労働時間計"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [社員CD]"
    xSql = xSql & ",[店舗CD]"
    If apintBusho > 0 Then
        xSql = xSql & ",[部署CD]"
    End If
    xSql = xSql & ") AS シフトデータ集計"
    xSql = xSql & " ON シフトデータ集計.集計社員CD = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND シフトデータ集計.[店舗CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD]"
    If apintBusho > 0 Then
        xSql = xSql & " AND シフトデータ集計.[部署CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[部署CD]"
    End If
    xSql = xSql & " LEFT JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = '9999/99/99'"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[ｼﾌﾄ順] = 0"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[表示順]"
    


   Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetJugyoinList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
   Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetJugyoinList(meisai_search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetJugyoinList = True
    
End Function

Sub asCaluculateCellHeight()
'************************************************************************
'*  関数名      : Sub asCaluculateCellHeight()
'*  機能概要    : セル高さ最大値とセル高さ合計を算出
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
    Dim xTempHeight
    Dim xRow
    Dim xRestIdx
    apintMaxCellHeight = 0
    apintTotalCellHeight = 0
    For xRow = 0 To apintJugyoinCnt - 1
        xTempHeight = afGetCellHeight(xRow)
        If apintMaxCellHeight < xTempHeight Then
            apintMaxCellHeight = xTempHeight
        End If
        apintTotalCellHeight = apintTotalCellHeight + xTempHeight
    Next
End Sub

Function afGetCellHeight(ByVal vRow)
'************************************************************************
'*  関数名      : Function afGetCellHeight
'*  機能概要    : セル高さを算出して取得する
'*  引数        : ByVal vRow : 行INDEX（0 ～ apintJugyoinCnt-1）
'*  戻り値      : セル高さ
'*  備考        : 管理区分の行数(※26文字を超えると折り返し)と休憩入力表示数でセルの高さが決まる。
'*              : (管理区分の行数:高さ)→(1,31), (2,31), (3,41), (4,54), (5,67), (6,80)
'*              : (休憩入力表示数:高さ)→(1,50), (2,74), (3,98)
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 24.8.20  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
    Dim xLen
    Dim xCount
    Dim xCountHyoka
    xCount = 0
    xLen = LenB(cfNullToDefault(aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_1, vRow), ""))
    If xLen > 0 Then xCount = xCount + 1
    If xLen > 26 Then xCount = xCount + 1
    xLen = LenB(cfNullToDefault(aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_2, vRow), ""))
    If xLen > 0 Then xCount = xCount + 1
    If xLen > 26 Then xCount = xCount + 1
    xLen = LenB(cfNullToDefault(aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_3, vRow), ""))
    If xLen > 0 Then xCount = xCount + 1
    If xLen > 26 Then xCount = xCount + 1
    xCountHyoka = 0
    xLen = LenB(cfNullToDefault(aparrJugyoinTbl(P_CON_JUGYOIN_HYOUKA, vRow), ""))
    If xLen > 0 Then xCountHyoka = xCountHyoka + 1
    If xLen > 10 Then xCountHyoka = xCountHyoka + 1
    If xCount < xCountHyoka Then
        xCount = xCountHyoka
    End If
    
    afGetCellHeight = 31
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        Select Case xCount
        Case 3
            afGetCellHeight = 41
        Case 4
            afGetCellHeight = 54
        Case 5
            afGetCellHeight = 67
        Case 6
            afGetCellHeight = 80
        Case Else
            afGetCellHeight = 31
        End Select
        Select Case apintInputRestTime
        Case P_CON_INPUT_REST_TIME_1TO1
            If afGetCellHeight < 50 Then
                afGetCellHeight = 50
            End If
        Case P_CON_INPUT_REST_TIME_1TO2
            If afGetCellHeight < 74 Then
                afGetCellHeight = 74
            End If
        Case P_CON_INPUT_REST_TIME_1TO3
            If afGetCellHeight < 98 Then
                afGetCellHeight = 98
            End If
        End Select
    End If
    If cfEqDeviceType(G_CON_DEVICE_IPAD) Then
        Select Case xCount
        Case 2
            afGetCellHeight = 50
        Case 3
            afGetCellHeight = 64
        Case 4
            afGetCellHeight = 85
        Case 5
            afGetCellHeight = 106
        Case 6
            afGetCellHeight = 127
        Case Else
            afGetCellHeight = 40
        End Select
        Select Case apintInputRestTime
        Case P_CON_INPUT_REST_TIME_1TO1
            If afGetCellHeight < 56 Then
                afGetCellHeight = 56
            End If
        Case P_CON_INPUT_REST_TIME_1TO2
            If afGetCellHeight < 83 Then
                afGetCellHeight = 83
            End If
        Case P_CON_INPUT_REST_TIME_1TO3
            If afGetCellHeight < 110 Then
                afGetCellHeight = 110
            End If
        End Select
    End If
    If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
        Select Case xCount
        Case 2
            afGetCellHeight = 40
        Case 3
            afGetCellHeight = 60
        Case 4
            afGetCellHeight = 80
        Case 5
            afGetCellHeight = 100
        Case 6
            afGetCellHeight = 120
        Case Else
            afGetCellHeight = 33
        End Select
        Select Case apintInputRestTime
        Case P_CON_INPUT_REST_TIME_1TO1
            If afGetCellHeight < 50 Then
                afGetCellHeight = 50
            End If
        Case P_CON_INPUT_REST_TIME_1TO2
            If afGetCellHeight < 74 Then
                afGetCellHeight = 74
            End If
        Case P_CON_INPUT_REST_TIME_1TO3
            If afGetCellHeight < 98 Then
                afGetCellHeight = 98
            End If
        End Select
    End If
End Function



Function afGetShiftBaseDataList()
'************************************************************************
'*  関数名      : Function afGetShiftBaseDataList
'*  機能概要    : シフトパターン基本データリスト取得（日付単位データ・勤務時間なし）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : aparrJugyoinDayTblにデータ構築
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    Const COL_SHAIN_CD              = 0
    Const COL_DATE                  = 1
    Const COL_WORK_KUBUN            = 2
    Const COL_RETIRE_FLG            = 3
    Const COL_COPY_FLG              = 4 '※複写フラグは入力支援の利用フラグとして使用
    Const COL_APPLY_COUNT           = 5
    Const COL_APPLY_WORK_KUBUN      = 6
    Const COL_APPLY_WORK_KUBUN_TYPE = 7
    Const COL_APPLY_DELEGATE_FLG    = 8
    Const COL_PATTERN_CD            = 9
    Const COL_OUEN_FLG              = 10
    Const COL_WORK_KUBUN_NAME       = 11
    Dim xSql
    Dim xParameterList
    Dim xPlaceName
    Dim objCommand
    Dim xKeyShainCd
    Dim xKeyDate
    Dim xShainCd
    Dim xDate
    Dim xWorkKubun
    Dim xWorkKubunName
    Dim xPatternCd
    Dim xApplyCount
    Dim xApplyWorkKubun
    Dim xApplyWorkKubunType
    Dim xApplyDelegateFlg
    Dim xApplyKubun
    Dim xSettingKubun
    Dim xRow
    Dim xCol
    Dim xIdx
    
    afGetShiftBaseDataList = False
    
    xPlaceName = "afGetShiftBaseDataList(meisai_search_vbs.asp)"
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " シフトデータ.[表示用社員CD]"        '0
    xSql = xSql & ",シフトデータ.[年月日]"              '1
    xSql = xSql & ",シフトデータ.[勤務区分]"            '2
    xSql = xSql & ",シフトデータ.[退職者ﾌﾗｸﾞ]"          '3
    xSql = xSql & ",シフトデータ.[複写ﾌﾗｸﾞ]"            '4
    xSql = xSql & ",シフトデータ.[申請数]"              '5
    xSql = xSql & ",シフトデータ.[申請_勤務区分]"       '6
    xSql = xSql & ",シフトデータ.[申請_勤務区分種別]"   '7
    xSql = xSql & ",シフトデータ.[申請_出勤OKﾌﾗｸﾞ]"     '8
    xSql = xSql & ",ISNULL(パターン情報.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) AS ｼﾌﾄﾊﾟﾀｰﾝCD" '9
    xSql = xSql & ",CASE WHEN シフトデータ.[所属店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND シフトデータ.[所属部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)    '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END AS 応援フラグ"                  '10
    xSql = xSql & ",[VM_勤怠基本勤務区分設定].[名称]"   '11
    xSql = xSql & ",シフトデータ.[表示順]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS シフトデータ WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [作成日時],[SESSIONID],[サーバー名],[社員CD],[年月日],[店舗CD],[部署CD],MAX([ｼﾌﾄﾊﾟﾀｰﾝCD]) AS ｼﾌﾄﾊﾟﾀｰﾝCD"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY [作成日時],[SESSIONID],[サーバー名],[社員CD],[年月日],[店舗CD],[部署CD]"
    xSql = xSql & ") AS パターン情報"
    xSql = xSql & " ON パターン情報.[作成日時] = シフトデータ.[作成日時]"
    xSql = xSql & " AND パターン情報.[SESSIONID] = シフトデータ.[SESSIONID]"
    xSql = xSql & " AND パターン情報.[サーバー名] = シフトデータ.[サーバー名]"
    xSql = xSql & " AND パターン情報.[社員CD] = シフトデータ.[社員CD]"
    xSql = xSql & " AND パターン情報.[年月日] = シフトデータ.[年月日]"
    xSql = xSql & " AND パターン情報.[店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND パターン情報.[部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)            '部署CD:Numeric(4, 0)
    Else
        xSql = xSql & " AND パターン情報.[部署CD] = [所属部署CD]"
    End If
    xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] WITH(NOLOCK)"
    xSql = xSql & " ON [VM_勤怠基本勤務区分設定].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [VM_勤怠基本勤務区分設定].[店舗CD] = シフトデータ.[店舗CD]"
    xSql = xSql & " AND [VM_勤怠基本勤務区分設定].[区分] = シフトデータ.[勤務区分]"
    xSql = xSql & " WHERE シフトデータ.[作成日時] = ?"
    xSql = xSql & " AND シフトデータ.[SESSIONID] = ?"
    xSql = xSql & " AND シフトデータ.[サーバー名] = ?"
    xSql = xSql & " AND シフトデータ.[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)       '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)         '年月日:Varchar(10)
    xSql = xSql & " ORDER BY"
    xSql = xSql & " シフトデータ.[表示順]"
    xSql = xSql & ",シフトデータ.[年月日]"
    
On Error Resume Next
    
    'ADODB.Commandオブジェクトを取得'
    Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, xPlaceName, apstrLogName, apblnConst_DebugMode)
    '★cfMkArraySearchData_Paramの処理を改造した形式でSQL発行★'
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        'DBアクセスエラー
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName, xSql, xParameterList, "Error", apstrLogName, True)
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    On Error GoTo 0
    
    If objRS.EOF Then
        'データ無し
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName & ":SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        'On Error Resume Next
        objRS.Close
        'On Error GoTo 0
        Set objCommand = Nothing
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Else
        'aparrJugyoinDayTbl配列にデータを格納
        xKeyShainCd = 0
        xKeyDate = "0000/00/00"
        xRow = -1
        xCol = -1
        Redim aparrJugyoinDayTbl(P_CON_IDX_MAX, apintTargetDays - 1, apintJugyoinCnt - 1)
        Do Until objRS.EOF
            'On Error Resume Next
            '社員CD
            xShainCd = CLng(objRS(COL_SHAIN_CD))
            '年月日
            xDate = CStr(objRS(COL_DATE))
            'On Error GoTo 0
            'ブレーク判定
            If xKeyShainCd <> xShainCd Or xKeyDate <> xDate Then
                If xKeyShainCd <> xShainCd Then
                    xRow = xRow + 1
                    xCol = 0
                Else
                    xCol = xCol + 1
                End If
                xKeyShainCd = xShainCd
                xKeyDate = xDate
                
                'On Error Resume Next
                '勤務区分
                xWorkKubun = CLng(objRS(COL_WORK_KUBUN))
                '勤務区分
                xWorkKubunName = CStr(objRS(COL_WORK_KUBUN_NAME))
                'ｼﾌﾄﾊﾟﾀｰﾝCD
                xPatternCd = CLng(objRS(COL_PATTERN_CD))
                '申請数
                xApplyCount = CLng(objRS(COL_APPLY_COUNT))
                '申請_勤務区分
                xApplyWorkKubun = CLng(objRS(COL_APPLY_WORK_KUBUN))
                '申請_勤務区分種別
                xApplyWorkKubunType = CLng(objRS(COL_APPLY_WORK_KUBUN_TYPE))
                '申請_出勤OKﾌﾗｸﾞ
                xApplyDelegateFlg = CLng(objRS(COL_APPLY_DELEGATE_FLG))
                'On Error GoTo 0
                '申請区分
                If xApplyCount = 0 Then
                    xApplyKubun = P_CON_APPLY_KUBUN_NONE
                Else
                    If xApplyDelegateFlg = 1 Then
                        xApplyKubun = P_CON_APPLY_KUBUN_DELEGATED
                    Else
                        If xApplyWorkKubunType = 1 Then
                            xApplyKubun = P_CON_APPLY_KUBUN_REST
                        Else
                            xApplyKubun = P_CON_APPLY_KUBUN_WORK
                        End If
                    End If
                End If
                '設定区分
                'On Error Resume Next
                If CLng(objRS(COL_OUEN_FLG)) = 1 Then
                    xSettingKubun = P_CON_SETTING_KUBUN_OUEN
                Else
                    If CLng(objRS(COL_RETIRE_FLG)) = 1 Then
                        xSettingKubun = P_CON_SETTING_KUBUN_DISABLED
                    Else
                        If CLng(objRS(COL_COPY_FLG)) = 1 Then
                            xSettingKubun = P_CON_SETTING_KUBUN_REFER
                        Else
                            xSettingKubun = P_CON_SETTING_KUBUN_INPUT
                        End If
                    End If
                End If
                'On Error GoTo 0
                'aparrJugyoinDayTblへのセット（キーブレーク後）
                Call asSetJugyoinDayTbl_BaseData(xCol, xRow, xShainCd, xDate, xWorkKubun, xWorkKubunName, xPatternCd, xApplyKubun, xSettingKubun, xApplyCount, xApplyWorkKubun, xApplyDelegateFlg)
            End If
            
            'On Error Resume Next
            objRS.MoveNext
            'On Error GoTo 0
        Loop
    End If
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName, xSql, xParameterList, "Error", apstrLogName, True)
    End If
    
    'On Error Resume Next
    objRS.Close
    'On Error GoTo 0
    Set objCommand = Nothing
    Set xParameterList = Nothing
    
    afGetShiftBaseDataList = True
    
End Function

Sub asSetJugyoinDayTbl_BaseData(ByVal vCol, ByVal vRow, ByVal vShainCd, ByVal vDate, ByVal vWorkKubun, ByVal vWorkKubunName, ByVal vPatternCd, _
                                ByVal vApplyKubun, ByVal vSettingKubun, ByVal vApplyCount, ByVal vApplyWorkKubun, ByVal vApplyDelegateFlg)
'************************************************************************
'*  関数名      : Sub asSetJugyoinDayTbl_BaseData()
'*  機能概要    : aparrJugyoinDayTblへのセット（シフトパターン基本データ）
'*  引数        : ByVal vCol                : 列INDEX（日付と対応）
'*              : ByVal vRow                : 行INDEX（従業員と対応）
'*              : ByVal vShainCd            : 表示用社員CD
'*              : ByVal vDate               : 年月日
'*              : ByVal vWorkKubun          : 勤務区分
'*              : ByVal vWorkKubunName      : 勤務区分名称
'*              : ByVal vPatternCd          : ｼﾌﾄﾊﾟﾀｰﾝCD
'*              : ByVal vApplyKubun         : 申請区分
'*              : ByVal vSettingKubun       : 設定区分
'*              : ByVal vApplyCount         : 申請数
'*              : ByVal vApplyWorkKubun     : 申請_勤務区分
'*              : ByVal vApplyDelegateFlg   : 申請_出勤OKﾌﾗｸﾞ
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xApplySymbol
    Dim xSettingClass
    Select Case vApplyKubun
    Case P_CON_APPLY_KUBUN_NONE
        xApplySymbol = P_CON_APPLY_SYMBOL_NONE
    Case P_CON_APPLY_KUBUN_WORK
        xApplySymbol = P_CON_APPLY_SYMBOL_WORK
    Case P_CON_APPLY_KUBUN_REST
        xApplySymbol = P_CON_APPLY_SYMBOL_REST
    Case P_CON_APPLY_KUBUN_DELEGATED
        xApplySymbol = P_CON_APPLY_SYMBOL_DELEGATED
    End Select
    Select Case vSettingKubun
    Case P_CON_SETTING_KUBUN_REFER
        xSettingClass = P_CON_SETTING_CLASS_REFER
    Case P_CON_SETTING_KUBUN_INPUT
        xSettingClass = P_CON_SETTING_CLASS_INPUT
    Case P_CON_SETTING_KUBUN_OUEN
        xSettingClass = P_CON_SETTING_CLASS_OUEN
    Case P_CON_SETTING_KUBUN_DISABLED
        xSettingClass = P_CON_SETTING_CLASS_DISABLED
    End Select
    'aparrJugyoinDayTblへのセット
    aparrJugyoinDayTbl(P_CON_IDX_SHAIN_CD,            vCol, vRow) = vShainCd          '社員CD
    aparrJugyoinDayTbl(P_CON_IDX_DATE,                vCol, vRow) = vDate             '年月日
    aparrJugyoinDayTbl(P_CON_IDX_WORK_KUBUN,          vCol, vRow) = vWorkKubun        '勤務区分
    aparrJugyoinDayTbl(P_CON_IDX_WORK_KUBUN_NAME,     vCol, vRow) = vWorkKubunName    '勤務区分名称
    aparrJugyoinDayTbl(P_CON_IDX_PATTERN_CD,          vCol, vRow) = vPatternCd        'パターンCD
    aparrJugyoinDayTbl(P_CON_IDX_APPLY_KUBUN,         vCol, vRow) = vApplyKubun       '申請区分
    aparrJugyoinDayTbl(P_CON_IDX_APPLY_SYMBOL,        vCol, vRow) = xApplySymbol      '申請記号
    aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN,       vCol, vRow) = vSettingKubun     '設定区分
    aparrJugyoinDayTbl(P_CON_IDX_SETTING_CLASS,       vCol, vRow) = xSettingClass     '設定class
    aparrJugyoinDayTbl(P_CON_IDX_OUEN_FLAG,           vCol, vRow) = 0                 '応援区分
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_WORK_KUBUN, vCol, vRow) = vWorkKubun        '（登録情報）勤務区分
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_PATTERN_CD, vCol, vRow) = vPatternCd        '（登録情報）パターンCD
    aparrJugyoinDayTbl(P_CON_IDX_APPLY_COUNT,         vCol, vRow) = vApplyCount       '（申請情報）申請数
    aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKKUBUN,     vCol, vRow) = vApplyWorkKubun   '（申請情報）勤務区分
    aparrJugyoinDayTbl(P_CON_IDX_APPLY_DELEGATEFLG,   vCol, vRow) = vApplyDelegateFlg '（申請情報）出勤OKﾌﾗｸﾞ
    aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKTIME_F,    vCol, vRow) = ""                '（申請情報）開始時刻
    aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKTIME_T,    vCol, vRow) = ""                '（申請情報）終了時刻
End Sub


Function afGetShiftInputDataList()
'************************************************************************
'*  関数名      : Function afGetShiftInputDataList
'*  機能概要    : シフト入力データリスト取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : aparrJugyoinDayTblにデータ構築
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    Const COL_SHAIN_CD      = 0
    Const COL_DATE          = 1
    Const COL_OUEN_TYPE     = 2
    Const COL_TENPO_CODE    = 3
    Const COL_BUSHO_CODE    = 4
    Const COL_TENPO_NAME    = 5
    Const COL_BUSHO_NAME    = 6
    Const COL_WORK_TIME_F   = 7
    Const COL_WORK_TIME_T   = 8
    Const COL_WORK_TIME     = 9
    Dim xSql
    Dim xParameterList
    Dim xPlaceName
    Dim objCommand
    Dim xKeyShainCd
    Dim xKeyDate
    Dim xKeyOuen
    Dim xShainCd
    Dim xDate
    Dim xWorkTime_F
    Dim xWorkTime_T
    Dim xWorkTime
    Dim xOuenTbl()
    Dim xOuenIdx
    Dim xRow
    Dim xCol
    Dim xIdx
    
    afGetShiftInputDataList = False
    
    xPlaceName = "afGetShiftInputDataList(meisai_search_vbs.asp)"
    Set apdicJugyoinDayOuenTbl = CreateObject("Scripting.Dictionary")
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " シフトデータ.[表示用社員CD]"  '0
    xSql = xSql & ",シフトデータ.[年月日]"        '1
    xSql = xSql & ",CASE WHEN 従業員単位データ.[店舗CD] = シフトデータ.[所属店舗CD]"
    If apintBusho > 0 Then
        xSql = xSql & " AND 従業員単位データ.[部署CD] = シフトデータ.[所属部署CD]"
    End If
    xSql = xSql & " THEN"
    xSql = xSql & " CASE WHEN 従業員単位データ.[店舗CD] = シフトデータ.[店舗CD]"
    If apintBusho > 0 Then
        xSql = xSql & " AND 従業員単位データ.[部署CD] = シフトデータ.[部署CD]"
    End If
    xSql = xSql & " THEN 0" '通常データ
    xSql = xSql & " ELSE 1" '応援出データ
    xSql = xSql & " END"
    xSql = xSql & " ELSE"
    xSql = xSql & " CASE WHEN 従業員単位データ.[店舗CD] = シフトデータ.[店舗CD]"
    If apintBusho > 0 Then
        xSql = xSql & " AND 従業員単位データ.[部署CD] = シフトデータ.[部署CD]"
    End If
    xSql = xSql & " THEN 2" '応援入データ
    xSql = xSql & " ELSE 3" '応援入従業員の他店舗勤務データ
    xSql = xSql & " END"
    xSql = xSql & " END AS 応援区分"            '2
    xSql = xSql & ",シフトデータ.[店舗CD]"      '3
    xSql = xSql & ",シフトデータ.[部署CD]"      '4
    xSql = xSql & ",[M_店舗].[店舗名称]"        '5
    xSql = xSql & ",[M_部署].[部署名称]"        '6
    xSql = xSql & ",シフトデータ.[出勤時間]"    '7
    xSql = xSql & ",シフトデータ.[退勤時間]"    '8
    xSql = xSql & ",シフトデータ.[労働時間]"    '9
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS シフトデータ WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 従業員単位データ WITH(NOLOCK)"
    xSql = xSql & " ON 従業員単位データ.[作成日時] = シフトデータ.[作成日時]"
    xSql = xSql & " AND 従業員単位データ.[SESSIONID] = シフトデータ.[SESSIONID]"
    xSql = xSql & " AND 従業員単位データ.[サーバー名] = シフトデータ.[サーバー名]"
    xSql = xSql & " AND 従業員単位データ.[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND 従業員単位データ.[社員CD] = シフトデータ.[社員CD]"
    xSql = xSql & " AND 従業員単位データ.[年月日] = '9999/99/99'"
    xSql = xSql & " AND 従業員単位データ.[ｼﾌﾄ順] = 0"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = シフトデータ.[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_部署] WITH(NOLOCK)"
    xSql = xSql & " ON [M_部署].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [M_部署].[部署CD] = シフトデータ.[部署CD]"
    xSql = xSql & " WHERE シフトデータ.[作成日時] = ?"
    xSql = xSql & " AND シフトデータ.[SESSIONID] = ?"
    xSql = xSql & " AND シフトデータ.[サーバー名] = ?"
    xSql = xSql & " AND シフトデータ.[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)       '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)         '年月日:Varchar(10)
    xSql = xSql & " ORDER BY"
    xSql = xSql & " シフトデータ.[社員CD]"
    xSql = xSql & ",シフトデータ.[年月日]"
    xSql = xSql & ",シフトデータ.[ｼﾌﾄ順]"
    
On Error Resume Next
    
    'ADODB.Commandオブジェクトを取得'
    Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, xPlaceName, apstrLogName, apblnConst_DebugMode)
    '★cfMkArraySearchData_Paramの処理を改造した形式でSQL発行★'
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        'DBアクセスエラー
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName, xSql, xParameterList, "Error", apstrLogName, True)
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName & ":SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        objRS.Close
        Set objCommand = Nothing
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Else
        'aparrJugyoinDayTbl配列にデータを格納
        xKeyShainCd = 0
        xKeyDate = "0000/00/00"
        xOuenIdx = -1
        xRow = -1
        xCol = -1
        Do Until objRS.EOF
            '社員CD
            xShainCd = CLng(objRS(COL_SHAIN_CD))
            '年月日
            xDate = CStr(objRS(COL_DATE))
            'ブレーク判定
            If xKeyShainCd <> xShainCd Or xKeyDate <> xDate Then
                If xOuenIdx > -1 Then
                    Call apdicJugyoinDayOuenTbl.add(xKeyOuen, xOuenTbl)
                End If
                xKeyShainCd = xShainCd
                xKeyDate = xDate
                xKeyOuen = CStr(xShainCd) & "_" & xDate
                xOuenIdx = -1
                xRow = afGetRowIndexByShainCd(xShainCd)
                xCol = afGetColIndexByDate(xDate, xRow)
                For xIdx = P_CON_IDX_WORKTIME_F To P_CON_IDX_RESTTIME3_T
                    aparrJugyoinDayTbl(xIdx, xCol, xRow) = ""
                Next
                For xIdx = P_CON_IDX_REGISTED_WORKTIME_F To P_CON_IDX_REGISTED_RESTTIME3_T
                    aparrJugyoinDayTbl(xIdx, xCol, xRow) = ""
                Next
            End If
            Select Case CLng(objRS(COL_OUEN_TYPE))
            Case 0  '通常データ
                'aparrJugyoinDayTblへのセット（出勤時間・退勤時間・休憩時間）
                xWorkTime_F = CStr(objRS(COL_WORK_TIME_F))
                xWorkTime_T = CStr(objRS(COL_WORK_TIME_T))
                xWorkTime   = CCur(objRS(COL_WORK_TIME))
                Call asSetJugyoinDayTbl_WorkTime(xCol, xRow, xWorkTime_F, xWorkTime_T, xWorkTime)
            Case 2  '応援入データ
                'aparrJugyoinDayTblへのセット（出勤時間・退勤時間・休憩時間）
                xWorkTime_F = CStr(objRS(COL_WORK_TIME_F))
                xWorkTime_T = CStr(objRS(COL_WORK_TIME_T))
                xWorkTime   = CCur(objRS(COL_WORK_TIME))
                Call asSetJugyoinDayTbl_WorkTime(xCol, xRow, xWorkTime_F, xWorkTime_T, xWorkTime)
                '応援区分に設定(エラーは無視)
                aparrJugyoinDayTbl(P_CON_IDX_OUEN_FLAG, xCol, xRow) = 1
                err = 0
            Case 1  '応援出データ
                '設定区分
                If aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, xRow) <> P_CON_SETTING_KUBUN_DISABLED Then
                    aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, xRow) = P_CON_SETTING_KUBUN_OUEN
                    aparrJugyoinDayTbl(P_CON_IDX_SETTING_CLASS, xCol, xRow) = P_CON_SETTING_CLASS_OUEN
                End If
                'apdicJugyoinDayOuenTblへセットするxOuenTblの構築（応援シフトデータ）
                xOuenIdx = xOuenIdx + 1
                ReDim Preserve xOuenTbl(P_CON_OUEN_IDX_MAX, xOuenIdx)
                xOuenTbl(P_CON_OUEN_TENPO_CODE, xOuenIdx) = CLng(objRS(COL_TENPO_CODE))
                xOuenTbl(P_CON_OUEN_BUSHO_CODE, xOuenIdx) = CLng(objRS(COL_BUSHO_CODE))
                xOuenTbl(P_CON_OUEN_TENPO_NAME, xOuenIdx) = CStr(objRS(COL_TENPO_NAME))
                xOuenTbl(P_CON_OUEN_BUSHO_NAME, xOuenIdx) = CStr(objRS(COL_BUSHO_NAME))
                xOuenTbl(P_CON_OUEN_WORK_TIME_F, xOuenIdx) = CStr(objRS(COL_WORK_TIME_F))
                xOuenTbl(P_CON_OUEN_WORK_TIME_T, xOuenIdx) = CStr(objRS(COL_WORK_TIME_T))
            Case Else
                '応援入従業員の他店舗勤務データはデータ対象外
                '応援区分に設定(エラーは無視)
                aparrJugyoinDayTbl(P_CON_IDX_OUEN_FLAG, xCol, xRow) = 1
                err = 0
            End Select
            objRS.MoveNext
        Loop
        If xOuenIdx > -1 Then
            Call apdicJugyoinDayOuenTbl.add(xKeyOuen, xOuenTbl)
        End If
    End If
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName, xSql, xParameterList, "Error", apstrLogName, True)
    End If
    
    objRS.Close
    Set objCommand = Nothing
    Set xParameterList = Nothing
    
    afGetShiftInputDataList = True
    
End Function

Sub asSetJugyoinDayTbl_WorkTime(ByVal vCol, ByVal vRow, ByVal vWorkTime_F, ByVal vWorkTime_T, ByVal vWorkTime)
'************************************************************************
'*  関数名      : Sub asSetJugyoinDayTbl_WorkTime()
'*  機能概要    : aparrJugyoinDayTblへのセット（出勤時間・退勤時間・休憩時間）
'*  引数        : ByVal vCol        : 列INDEX（日付と対応）
'*              : ByVal vRow        : 行INDEX（従業員と対応）
'*              : ByVal vWorkTime_F : 出勤時間
'*              : ByVal vWorkTime_T : 退勤時間
'*              : ByVal vWorkTime   : 労働時間
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    If aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, vCol, vRow) = "" Then
        '出退勤
        aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, vCol, vRow) = vWorkTime_F
        aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow) = vWorkTime_T
        aparrJugyoinDayTbl(P_CON_IDX_WORK_TIME, vCol, vRow) = vWorkTime
    Else
        If aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_F, vCol, vRow) = "" Then
            '休憩１
            aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_F, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow)
            aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_T, vCol, vRow) = vWorkTime_F
            aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow) = vWorkTime_T
        Else
            If aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_F, vCol, vRow) = "" Then
                '休憩２
                aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_F, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow)
                aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_T, vCol, vRow) = vWorkTime_F
                aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow) = vWorkTime_T
            Else
                If aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_F, vCol, vRow) = "" Then
                    '休憩３
                    aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_F, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow)
                    aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_T, vCol, vRow) = vWorkTime_F
                    aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow) = vWorkTime_T
                Else
                    '休憩が４回以上
                    aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow) = vWorkTime_T
                End If
            End If
        End If
        aparrJugyoinDayTbl(P_CON_IDX_WORK_TIME, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_WORK_TIME, vCol, vRow) + vWorkTime
    End If
    
    '登録情報の設定（出勤時間・退勤時間・休憩時間）
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_WORKTIME_F, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, vCol, vRow)
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_WORKTIME_T, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow)
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME1_F, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_F, vCol, vRow)
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME1_T, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_T, vCol, vRow)
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME2_F, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_F, vCol, vRow)
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME2_T, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_T, vCol, vRow)
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME3_F, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_F, vCol, vRow)
    aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME3_T, vCol, vRow) = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_T, vCol, vRow)
End Sub



Function afGetShiftApplyDataList()
'************************************************************************
'*  関数名      : Function afGetShiftApplyDataList
'*  機能概要    : シフト申請データリストを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : aparrJugyoinDayTblにデータ設定
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Const COL_SHAIN_CD              = 0
    Const COL_DATE                  = 1
    Const COL_WORK_TIME_F           = 2
    Const COL_WORK_TIME_T           = 3
    Dim xSql
    Dim xParameterList
    Dim xPlaceName
    Dim objCommand
    Dim xKeyShainCd
    Dim xKeyDate
    Dim xShainCd
    Dim xDate
    Dim xWorkTime_F
    Dim xWorkTime_T
    Dim xRow
    Dim xCol
    Dim xIdx
    
    afGetShiftApplyDataList = False
    
    xPlaceName = "afGetShiftApplyDataList(meisai_search_vbs.asp)"
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_社員].[表示用社員CD]"    '0
    xSql = xSql & ",シフト申請データ.[年月日]"  '1
    xSql = xSql & ",CASE WHEN ISNULL(シフト申請データ.出勤OKﾌﾗｸﾞ, 0) = 1 THEN '' ELSE ISNULL(NULLIF(シフト申請データ.[出勤時間],'99:99'), '') END AS 出勤時間"
    xSql = xSql & ",CASE WHEN ISNULL(シフト申請データ.出勤OKﾌﾗｸﾞ, 0) = 1 THEN '' ELSE ISNULL(NULLIF(シフト申請データ.[退勤時間],'99:99'), '') END AS 退勤時間"
    xSql = xSql & " FROM [E_ｼﾌﾄ申請F] AS シフト申請データ WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = シフト申請データ.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = シフト申請データ.[社員CD]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = シフト申請データ.[企業CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = シフト申請データ.[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = シフト申請データ.[年月日]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)       '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)         '年月日:Varchar(10)
    xSql = xSql & ")"
    xSql = xSql & " AND シフト申請データ.[店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND シフト申請データ.[部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " シフト申請データ.[社員CD]"
    xSql = xSql & ",シフト申請データ.[年月日]"
    xSql = xSql & ",CASE WHEN シフト申請データ.[出勤時間] >= ? THEN 0 ELSE 1 END"
    Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)
    xSql = xSql & ",シフト申請データ.[出勤時間]"
    
On Error Resume Next
    
    'ADODB.Commandオブジェクトを取得'
    Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, xPlaceName, apstrLogName, apblnConst_DebugMode)
    '★cfMkArraySearchData_Paramの処理を改造した形式でSQL発行★'
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        'DBアクセスエラー
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName, xSql, xParameterList, "Error", apstrLogName, True)
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し（正常）
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName & ":SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        objRS.Close
        Set objCommand = Nothing
        Set xParameterList = Nothing
        afGetShiftApplyDataList = True
        Exit Function
    Else
        'aparrJugyoinDayTbl配列にデータを格納
        xKeyShainCd = 0
        xKeyDate = "0000/00/00"
        xRow = -1
        xCol = -1
        Do Until objRS.EOF
            '社員CD
            xShainCd = CLng(objRS(COL_SHAIN_CD))
            '年月日
            xDate = CStr(objRS(COL_DATE))
            'ブレーク判定
            If xKeyShainCd <> xShainCd Or xKeyDate <> xDate Then
                xKeyShainCd = xShainCd
                xKeyDate = xDate
                xRow = afGetRowIndexByShainCd(xShainCd)
                xCol = afGetColIndexByDate(xDate, xRow)
            End If
            'aparrJugyoinDayTblへのセット（出勤時間・退勤時間・休憩時間）
            xWorkTime_F = CStr(objRS(COL_WORK_TIME_F))
            xWorkTime_T = CStr(objRS(COL_WORK_TIME_T))
            '申請情報の設定（出勤時間・退勤時間）
            If aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKTIME_F, xCol, xRow) = "" Then
                aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKTIME_F, xCol, xRow) = xWorkTime_F
            End If
            aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKTIME_T, xCol, xRow) = xWorkTime_T
            
            objRS.MoveNext
        Loop
    End If
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, xPlaceName, xSql, xParameterList, "Error", apstrLogName, True)
    End If
    
    objRS.Close
    Set objCommand = Nothing
    Set xParameterList = Nothing
    
    afGetShiftApplyDataList = True
    
End Function



Function afGetRowIndexByShainCd(ByVal vShainCd)
'************************************************************************
'*  関数名      : Function afGetRowIndexByShainCd
'*  機能概要    : 行INDEXの取得
'*  引数        : ByVal vShainCd : 表示用社員CD(IN)
'*  戻り値      : 行INDEX
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xRow
    For xRow = 0 To apintJugyoinCnt - 1
        If aparrJugyoinDayTbl(P_CON_IDX_SHAIN_CD, 0, xRow) = vShainCd Then
            Exit For
        End If
    Next
    afGetRowIndexByShainCd = xRow
End Function

Function afGetColIndexByDate(ByVal vDate, ByVal vRow)
'************************************************************************
'*  関数名      : Function afGetColIndexByDate
'*  機能概要    : 列INDEXの取得
'*  引数        : ByVal vDate : 年月日(IN)
'*              : ByVal vRow  : 行INDEX(IN)
'*  戻り値      : 列INDEX
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xCol
    For xCol = 0 To apintTargetDays - 1
        If aparrJugyoinDayTbl(P_CON_IDX_DATE, xCol, vRow) = vDate Then
            Exit For
        End If
    Next
    afGetColIndexByDate = xCol
End Function


Function afGetCountShiftCopyBaseList(ByVal vdateKikanFrom, ByVal vdateKikanTo)
'************************************************************************
'*  関数名      : Function afGetCountShiftCopyBaseList
'*  機能概要    : 複写元合計シフト人数のカウントリストを取得
'*  引数        : ByVal vdateKikanFrom   : 複写元開始日
'*              : ByVal vdateKikanTo     : 複写元終了日
'*  戻り値      : True:正常時、False:異常時
'*  備考        : aparrCountShiftCopyBaseTblに取得
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xTmpCnt
    Dim xSql
    Dim xParameterList
    
    afGetCountShiftCopyBaseList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(日別シフトカウント.人数, 0) AS 人数"
    xSql = xSql & " FROM [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 日別シフト社員.年月日"
    xSql = xSql & ",COUNT(日別シフト社員.[社員CD]) AS 人数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " [年月日]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(vdateKikanFrom, 10)      '年月日:Varchar(10)
    Call xParameterList.AddVarchar(vdateKikanTo, 10)        '年月日:Varchar(10)
    xSql = xSql & " AND [出勤時間] <> ''"
    xSql = xSql & ") AS 日別シフト社員"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 日別シフト社員.年月日"
    xSql = xSql & ") AS 日別シフトカウント"
    xSql = xSql & " ON 日別シフトカウント.年月日 = [Z_年月日].[年月日]"
    xSql = xSql & " WHERE [Z_年月日].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [Z_年月日].[年月日]"
    Call xParameterList.AddVarchar(vdateKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(vdateKikanTo, 10)     '年月日:Varchar(10)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTmpCnt, aparrCountShiftCopyBaseTbl, "afGetCountShiftCopyBaseList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetCountShiftCopyBaseList(meisai_search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetCountShiftCopyBaseList = True
    
End Function


Function afGetRequiredNumberList()
'************************************************************************
'*  関数名      : Function afGetRequiredNumberList
'*  機能概要    : 必要合計人数リストを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : aparrRequiredNumberTblに取得
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xTmpCnt
    Dim xSql
    Dim xParameterList
    
    afGetRequiredNumberList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(日別時間別人員.合計必要人員, 0) AS 合計必要人員"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & " FROM [Z_年月日]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [年月日]"
    xSql = xSql & ",SUM([人数]) AS 合計必要人員"
    xSql = xSql & " FROM [E_日別時間別人員F]"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND [部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)    '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [時間] = 99"
    xSql = xSql & " AND [分] = 99"
    xSql = xSql & " GROUP BY [年月日]"
    xSql = xSql & ") AS 日別時間別人員"
    xSql = xSql & " ON 日別時間別人員.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " WHERE [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTmpCnt, aparrRequiredNumberTbl, "afGetRequiredNumberList(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetRequiredNumberList(meisai_search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetRequiredNumberList = True
    
End Function


Function afGetTotalInfo()
'************************************************************************
'*  関数名      : Function afGetTotalInfo
'*  機能概要    : 総計情報（総労働時間・シフト人件費・シフト人件費率）取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : apstrTotalWorkTime・apstrTotalShiftJinkenHi・apstrRateOfShiftJinkenHiに取得
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xListCnt
    Dim xListTbl()
    
    afGetTotalInfo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(SUM(シフト集計.労働時間計), 0) AS 総労働時間"
    xSql = xSql & ",ISNULL(SUM(シフト集計.人件費計), 0) AS シフト人件費"
    xSql = xSql & ",ISNULL(SUM(ISNULL(ROUND(シフト集計.人件費計/NULLIF(売上予算集計.予算金額, 0) * 100, 2), 0)), 0) AS シフト人件費率"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [VM_店舗別勤怠設定].[金額計算端数]"
    xSql = xSql & ",SUM(ISNULL(シフトデータ.労働時間, 0)) AS 労働時間計"
    xSql = xSql & ",CASE [VM_店舗別勤怠設定].[金額計算端数]"
    xSql = xSql & " WHEN 0 THEN ROUND(SUM(ISNULL(シフトデータ.人件費, 0)) + SUM(ISNULL(シフトデータ.月給人件費, 0)) + 0.499, 0)"
    xSql = xSql & " WHEN 1 THEN FLOOR(SUM(ISNULL(シフトデータ.人件費, 0)) + SUM(ISNULL(シフトデータ.月給人件費, 0)))"
    xSql = xSql & " WHEN 2 THEN ROUND(SUM(ISNULL(シフトデータ.人件費, 0)) + SUM(ISNULL(シフトデータ.月給人件費, 0)), 0)"
    xSql = xSql & " END AS 人件費計"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 社員年月日ワーク.[企業CD]"
    xSql = xSql & ",社員年月日ワーク.[社員CD]"
    xSql = xSql & ",社員年月日ワーク.[年月日]"
    xSql = xSql & ",社員年月日ワーク.所属店舗CD"
    xSql = xSql & ",社員年月日ワーク.所属部署CD"
    xSql = xSql & ",集計ワーク.労働時間"
    xSql = xSql & ",集計ワーク.人件費"
    xSql = xSql & ",CASE WHEN 社員年月日ワーク.所属店舗CD = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND 社員年月日ワーク.所属部署CD = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)    '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " THEN (CASE WHEN 社員年月日ワーク.[年月日] = [WE_月給人件費F].[実績月末日] THEN ISNULL([WE_月給人件費F].[月末人件費], 0) ELSE ISNULL([WE_月給人件費F].[日割人件費], 0) END)"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS 月給人件費"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " CROSS JOIN [Z_年月日]"
    xSql = xSql & " LEFT JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)    '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & ") AS 社員年月日ワーク"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & ",SUM([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[労働時間]) AS 労働時間"
    xSql = xSql & ",SUM([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[人件費]) AS 人件費"
    xSql = xSql & ",ISNULL(全集計ワーク.労働時間, 0) AS 全労働時間"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & ",SUM([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[労働時間]) AS 労働時間"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & ") AS 全集計ワーク"
    xSql = xSql & " ON 全集計ワーク.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & " AND 全集計ワーク.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & " AND 全集計ワーク.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & " AND 全集計ワーク.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND 全集計ワーク.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND 全集計ワーク.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[部署CD] = ?"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)    '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & ",ISNULL(全集計ワーク.労働時間, 0)"
    xSql = xSql & ") AS 集計ワーク"
    xSql = xSql & " ON 集計ワーク.[作成日時] = 社員年月日ワーク.[作成日時]"
    xSql = xSql & " AND 集計ワーク.[SESSIONID] = 社員年月日ワーク.[SESSIONID]"
    xSql = xSql & " AND 集計ワーク.[企業CD] = 社員年月日ワーク.[企業CD]"
    xSql = xSql & " AND 集計ワーク.[社員CD] = 社員年月日ワーク.[社員CD]"
    xSql = xSql & " AND 集計ワーク.[年月日] = 社員年月日ワーク.[年月日]"
    xSql = xSql & " LEFT JOIN [WE_月給人件費F] WITH(NOLOCK)"
    xSql = xSql & " ON [WE_月給人件費F].[SESSIONID] = 社員年月日ワーク.[SESSIONID]"
    xSql = xSql & " AND [WE_月給人件費F].[作成日時] = 社員年月日ワーク.[作成日時]"
    xSql = xSql & " AND [WE_月給人件費F].[企業CD] = 社員年月日ワーク.[企業CD]"
    xSql = xSql & " AND [WE_月給人件費F].[社員CD] = 社員年月日ワーク.[社員CD]"
    xSql = xSql & " AND [WE_月給人件費F].[月度開始日] <= 社員年月日ワーク.[年月日]"
    xSql = xSql & " AND [WE_月給人件費F].[月度終了日] >= 社員年月日ワーク.[年月日]"
    xSql = xSql & ") AS シフトデータ"
    xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] WITH(NOLOCK)"
    xSql = xSql & " ON [VM_店舗別勤怠設定].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = シフトデータ.所属店舗CD"
    xSql = xSql & " GROUP BY [VM_店舗別勤怠設定].[金額計算端数]"
    xSql = xSql & ") AS シフト集計"
    xSql = xSql & " CROSS JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " SUM([金額]) AS 予算金額"
    xSql = xSql & " FROM [A_日別売上予算F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [A_日別売上予算F].[企業CD] = ?"
    xSql = xSql & " AND [A_日別売上予算F].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [A_日別売上予算F].[売上日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & ") AS 売上予算集計"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "afGetTotalInfo(meisai_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetTotalInfo(meisai_search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
        apstrTotalWorkTime       = FormatNumber(xListTbl(0, 0), 2, -1, 0, -1) '小数部2桁・桁区切りあり
        apstrTotalShiftJinkenHi  = FormatNumber(xListTbl(1, 0), 0, -1, 0, -1) '整数・桁区切りあり
        apstrRateOfShiftJinkenHi = FormatNumber(xListTbl(2, 0), 2, -1, 0, -1) '小数部2桁・桁区切りあり
    End Select
    Set xParameterList = Nothing
    
    afGetTotalInfo = True
    
End Function
%>
