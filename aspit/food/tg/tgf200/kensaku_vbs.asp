<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.3.9   部門セレクトから値が渡ってこなかった場合の対策    by 森川
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.3.9   部門セレクトから値が渡ってこなかった場合の対策    by 森川
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************
    Dim xIsDefault
    Dim xTemp
    Dim xIdx
    
    Call csCollectOperationLog("初期表示")
    Call csOutputLogDebug("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面", apblnConst_DebugMode)
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apintDisplayCount               = csLoadCookieInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apintSortOrder                  = csLoadCookieInt("intSortOrder", P_CON_SORT_ORDER_HACCHU_BUNRUI)
    apintShowShokuzaiCode           = csLoadCookieInt("intShowShokuzaiCode", P_CON_SHOW_SHOKUZAI_CODE_SHOW)
    apdateTanaoroshiDate            = cfFormatDateYMD(Now)
    aplngKigyo                      = 0
    apintTenpo                      = 0
    apintBumon                      = 0
    aplngHacchuBunrui               = 0
    apintSyokuzaiDaiBunrui          = 0
    apintSyokuzaiChuBunrui          = 0
    apstrKigyoShokuzaiCodeFrom      = ""
    apstrKigyoShokuzaiCodeTo        = ""
    apstrKigyoShokuzaiCode          = ""
    apintKigyoShokuzaiCodeMethod    = csLoadCookieInt("intKigyoShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrKigyoShokuzaiName          = ""
    apintHanseihinKubun             = csLoadCookieInt("intHanseihinKubun", P_CON_HANSEIHIN_KUBUN_ALL)
    apintIncludeKeihiKamokuShokuzai = csLoadCookieInt("intIncludeKeihiKamokuShokuzai", P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE)
    apintTanaoroshiInputStatus      = P_CON_TANAOROSHI_INPUT_STATUS_ALL
    apblnShowOnlyZaikoPositive      = csLoadCookieBool("blnShowOnlyZaikoPositive", True)
    apblnFilterNoUseShokuzai        = csLoadCookieBool("blnFilterNoUseShokuzai", False)
    apintMonthOfNoUseForFilter      = csLoadCookieInt("intMonthOfNoUseForFilter", 1)
    aplngTanaCalendarCnt            = 0
    apstrSystemDate                 = ""
    Erase aparrTanaCalendarTbl
    
    
    '--------------------------------------------------
    '画面遷移関連処理
    '--------------------------------------------------
    apintPageMove = apRequestDataMap.GetInt("hidPageMove", 0)
    Select Case apintPageMove
    Case 1
        '画面遷移してきた
        '★Requestからデータを取得する
        apintDisplayCount               = apRequestDataMap.GetInt("intDisplayCount", apintDisplayCount)
        apintSortOrder                  = apRequestDataMap.GetInt("intSortOrder", apintSortOrder)
        apintShowShokuzaiCode           = apRequestDataMap.GetInt("intShowShokuzaiCode", apintShowShokuzaiCode)
        apdateTanaoroshiDate            = apRequestDataMap.GetStrNullToDefault("dateTanaoroshiDate", apdateTanaoroshiDate)
        aplngKigyo                      = apRequestDataMap.GetLng("lngKigyo", aplngKigyo)
        apintTenpo                      = apRequestDataMap.GetInt("intTenpo", apintTenpo)
        apintBumon                      = apRequestDataMap.GetInt("intBumon", apintBumon)
        aplngHacchuBunrui               = apRequestDataMap.GetLng("lngHacchuBunrui", aplngHacchuBunrui)
        apintSyokuzaiDaiBunrui          = apRequestDataMap.GetInt("intSyokuzaiDaiBunrui", apintSyokuzaiDaiBunrui)
        apintSyokuzaiChuBunrui          = apRequestDataMap.GetInt("intSyokuzaiChuBunrui", apintSyokuzaiChuBunrui)
        apstrKigyoShokuzaiCodeFrom      = apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCodeFrom", apstrKigyoShokuzaiCodeFrom)
        apstrKigyoShokuzaiCodeTo        = apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCodeTo", apstrKigyoShokuzaiCodeTo)
        apstrKigyoShokuzaiCode          = apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCode", apstrKigyoShokuzaiCode)
        apintKigyoShokuzaiCodeMethod    = apRequestDataMap.GetInt("intKigyoShokuzaiCodeMethod", apintKigyoShokuzaiCodeMethod)
        apstrKigyoShokuzaiName          = apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiName", apstrKigyoShokuzaiName)
        apintHanseihinKubun             = apRequestDataMap.GetInt("intHanseihinKubun", apintHanseihinKubun)
        apintIncludeKeihiKamokuShokuzai = apRequestDataMap.GetInt("intIncludeKeihiKamokuShokuzai", apintIncludeKeihiKamokuShokuzai)
        apintTanaoroshiInputStatus      = apRequestDataMap.GetInt("intTanaoroshiInputStatus", apintTanaoroshiInputStatus)
        apblnShowOnlyZaikoPositive      = apRequestDataMap.GetBoolNullToDefault("blnShowOnlyZaikoPositive", apblnShowOnlyZaikoPositive)
        apblnFilterNoUseShokuzai        = apRequestDataMap.GetBoolNullToDefault("blnFilterNoUseShokuzai", apblnFilterNoUseShokuzai)
        apintMonthOfNoUseForFilter      = apRequestDataMap.GetInt("intMonthOfNoUseForFilter", apintMonthOfNoUseForFilter)
    End Select
    
    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    
    '[M_在庫ｺﾝﾄﾛｰﾙ]情報を取得
    If Not afGetZaikoCtl(aplngKigyo, apobjZaikoCtl) Then
        If apintResultCode = G_CON_RESULT_CODE_NO_DATA Then
            apintErrorCode = 103
        Else
            apintErrorCode = apintResultCode
        End If
        Exit Sub
    End If
    
    '[M_発注ｺﾝﾄﾛｰﾙ]情報を取得
    If Not afGetHacchuControl(apobjZaikoCtl.lngKigyo, apobjHacchuControl) Then
        apintErrorCode = apintResultCode
        Exit Sub
    End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apobjZaikoCtl.lngKigyo, apintKessanDay, apintGatsudoFlg)) Then
        If apintResultCode = G_CON_RESULT_CODE_NO_DATA Then
            apintErrorCode = 101
        Else
            apintErrorCode = apintResultCode
        End If
        Exit Sub
    End If
    
    '発注分類使用期間を取得
    Call csGetGetudoDate(apobjZaikoCtl.strShimeYM, apintKessanDay, apintGatsudoFlg, apdateHacchuBunruiUseDateFrom, xTemp)
    Call csGetGetudoDate(apobjZaikoCtl.strShimeYMNext2, apintKessanDay, apintGatsudoFlg, xTemp, apdateHacchuBunruiUseDateTo)
    
    If apblnIsTenpo Then
        '棚卸カレンダー情報を取得
        If Not(afGetTanaoroshiCalendarInfo(aplngLogonKigyoCd, apintLogonTenpoCd, apobjZaikoCtl, aplngTanaCalendarCnt, aparrTanaCalendarTbl)) Then
            apintErrorCode = apintResultCode
            Exit Sub
        End If
    End If
    If apobjZaikoCtl.blnShow_idNotUseTanaoroshiCalendar And Request("dateTanaoroshiDate") = "" Then
        '棚卸実施日の初期値を取得（kensaku_js.aspのasRefreshTanaoroshiDateListSubと同じロジック）
        If apobjZaikoCtl.blnShow_idDateTanaoroshiDate Then
            xIsDefault = False
            If apobjZaikoCtl.intTanaDayDisplayKubun = P_CON_TANA_DAY_DISPLAY_KUBUN_SHOW Then
                If apobjZaikoCtl.intDefaultTanaDayKubun = P_CON_DEFAULT_TANA_DAY_KUBUN_PREV_DAY_BEFORE Then
                    apdateTanaoroshiDate = cfFormatDateYMD(DateAdd("d", -1, apdateTanaoroshiDate))
                End If
                For xIdx = 0 To 6
                    If apobjZaikoCtl.blnShow_lblIsEndOfMonthTanaoroshi Then
                        If (apintKessanDay = 99 And Day(apdateTanaoroshiDate) = cfGetDaysInMonth(apdateTanaoroshiDate)) Or (apintKessanDay = Day(apdateTanaoroshiDate)) Then
                            xIsDefault = True
                            Exit For
                        End If
                    End If
                    If apobjZaikoCtl.intWeekTanaExecKubun = P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY Or _
                       apobjZaikoCtl.intWeekTanaExecKubun = P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY_FIXED Then
                        If apobjZaikoCtl.intWeekdayTanaKubun(Weekday(apdateTanaoroshiDate)) = 1 Then
                            xIsDefault = True
                            Exit For
                        End If
                    End If
                    apdateTanaoroshiDate = cfFormatDateYMD(DateAdd("d", -1, apdateTanaoroshiDate))
                Next
                If Not xIsDefault Then
                    If apobjZaikoCtl.blnShow_lblIsEndOfMonthTanaoroshi Then
                        For xIdx = 0 To 30
                            If (apintKessanDay = 99 And Day(apdateTanaoroshiDate) = cfGetDaysInMonth(apdateTanaoroshiDate)) Or (apintKessanDay = Day(apdateTanaoroshiDate)) Then
                                xIsDefault = True
                                Exit For
                            End If
                            apdateTanaoroshiDate = cfFormatDateYMD(DateAdd("d", -1, apdateTanaoroshiDate))
                        Next
                    End If
                End If
            End If
            If Not xIsDefault Then
                apdateTanaoroshiDate = ""
            End If
        Else
            apdateTanaoroshiDate = apobjZaikoCtl.strShimeYMNext
        End If
    End If
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    '部門基点日の算出
    Call csGetGetudoDate(apobjZaikoCtl.strShimeYM, apintKessanDay, apintGatsudoFlg, apstrBumonKitenDate, apstrShimeEndDate)
    
    If apintFcMode = G_CON_FC_MODE_SEE Then
        '企業リストの存在チェック
        If Not cfIsExistKigyoList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL, apblnConst_DebugMode) Then
            apintErrorCode = 101
            Exit sub
        End If
    End If
    If Not(apblnIsTenpo) Then
        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
            apintErrorCode = 102
            Exit Sub
        End If
    End If
    '部門リストの存在チェック
    apblnExistBumon = cfIsExistBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrBumonKitenDate, apblnConst_DebugMode)
    
End Sub
%>
