<!-- objZaikoCtl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : objZaikoCtl.asp
'*  機能概要    : [M_在庫ｺﾝﾄﾛｰﾙ]の情報格納用クラスの定義asp
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'*              : Rev 19.9.10 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.8.07  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

Class ZaikoCtl
'************************************************************************
'*  クラス名    : Class ZaikoCtl
'*  機能概要    : [M_在庫ｺﾝﾄﾛｰﾙ]の情報格納用クラス
'*  備考        : 入れ物として使用が中心のためフィールドがPublic
'************************************************************************
    Public lngKigyo                                 '企業CD
    Public strShimeYM                               '締年月
    Public intTankaCalcKubun                        '単価計算区分（0:最終仕入単価、1:月別総平均単価、2:マスタ単価、3:先入先出法単価）
    Public blnShowRironZaiko                        '理論在庫表示可否（理論在庫表示区分＝1か否か）
    Public intWeekdayTanaKubun1                     '曜日棚卸区分1
    Public intWeekdayTanaKubun2                     '曜日棚卸区分2
    Public intWeekdayTanaKubun3                     '曜日棚卸区分3
    Public intWeekdayTanaKubun4                     '曜日棚卸区分4
    Public intWeekdayTanaKubun5                     '曜日棚卸区分5
    Public intWeekdayTanaKubun6                     '曜日棚卸区分6
    Public intWeekdayTanaKubun7                     '曜日棚卸区分7
    Public intMonthEndTanaKubun                     '月末棚卸区分（0:実施しない、1:実施する、2:月末のみ実施する）
    Public intTanaDayDisplayKubun                   '棚卸日表示区分（0:初期表示しない、1:初期表示する）
    Public intTankaTaniUseKubun                     '単価単位使用区分（1:使用する、2:棚卸単位優先）
    Public blnUseHacchuTani                         '発注単位使用可否（発注単位使用区分＝1か否か）
    Public blnUseTanaoroshiTani                     '棚卸単位使用可否（棚卸単位使用区分＝1か否か）
    Public blnUseChoriTani                          '調理単位使用可否（調理単位使用区分＝1か否か）
    Public intBunruiBetsuTanaKubun                  '分類別棚卸区分（0:食材単位、1:発注分類単位、2:ロケーション単位）
    Public intTanaMoneyCalcKubun                    '棚卸金額計算方法区分（1:全単位分の数量集計後に棚卸単価を乗算、2:中間棚卸の金額を集計）
    Public intKeihiKamokuZaikoKeijouKubun           '経費科目在庫計上区分（0:計上しない、1:計上する）
    Public intTankaCalcKubunBT                      '単価計算区分2（0:部門単位、1:店舗単位）
    Public intTanaRironUseKubun                     '棚卸理論値使用区分（0:棚卸数=0とする、1:棚卸数=理論数とする）
    Public intTanaCalenderUseKubun                  '棚卸ｶﾚﾝﾀﾞｰ使用区分（0:使用しない、1:使用する（企業単位）、2:使用する（店舗単位））
    Public intTanaoroshiExecKubun                   '棚卸実施区分（1:部門単位、2:店舗単位）
    Public intTankaCalcMonth                        '単価計算区分詳細（0:設定なし、1～12:引継期間）
    Public intWeekTanaExecKubun                     '週棚卸区分（0:曜日指定しない、1:曜日指定する（固定）、2:曜日指定する（任意））
    Public intDefaultTanaDayKubun                   '棚卸日直近表示区分（0:前日以前の直近、1:当日を含む直近）
    Public blnShowZenTanaAmount                     '前回棚卸数表示可否（前回棚卸数表示区分＝1か否か）
    Public blnShowNyukoAmount                       '入庫数表示可否（入庫数表示区分＝1か否か）
    Public blnShowShukkoAmount                      '出庫数表示可否（出庫数表示区分＝1か否か）
    Public blnUseValidateWarning                    '警告判定使用可否（棚卸入力警告機能使用ﾌﾗｸﾞ＝1(使用する(前回棚>0 or 今回入庫>0))か否か）
    Public blnUseValidateError                      'エラー判定使用可否（棚卸入力数ﾁｪｯｸ機能使用ﾌﾗｸﾞ＝1(使用する(使用する(前回棚+今回入出庫数<棚卸入力値))か否か）
    Public blnHanseihinControlFlg                   '半製品区分制御機能使用ﾌﾗｸﾞ（0:使用しない、1:使用する）
    Public blnBikoDispFlg                           '備考表示ﾌﾗｸﾞ（0:表示しない、1:表示する）
    Public blnHacchuBunruiDispControlUse            '発注分類表示内容_使用ﾌﾗｸﾞ（0:使用しない、1:使用する）
    Public blnTanaorosiEndMonthFutureDayPermission  '当月末棚卸未来日許可ﾌﾗｸﾞ(0:許可しない、1:許可する)
    Public intTankaCalcKubun_Han                    '単価計算区分_半製品（1:食材の設定に準拠する、2:マスタ単価）
    Public strSystemDate                            'DBのシステム日付
    
    Sub Class_Initialize()
    '************************************************************************
    '*  関数名      : Function Class_Initialize
    '*  機能概要    : 初期化用に必須
    '************************************************************************
    End Sub
    
    Sub Class_Terminate()
    '************************************************************************
    '*  関数名      : Function Class_Terminate
    '*  機能概要    : 後処理用に必須
    '************************************************************************
    End Sub
    
    Public Property Get intWeekdayTanaKubun(ByVal vIdx)
    '************************************************************************
    '*  関数名      : Public Property Get intWeekdayTanaKubun
    '*  機能概要    : 曜日棚卸区分1～7の取得
    '*  引数        : ByVal vIdx : 1～7
    '*  戻り値      : 曜日棚卸区分1～7
    '************************************************************************
        Select Case vIdx
        Case 1
            intWeekdayTanaKubun = intWeekdayTanaKubun1
        Case 2
            intWeekdayTanaKubun = intWeekdayTanaKubun2
        Case 3
            intWeekdayTanaKubun = intWeekdayTanaKubun3
        Case 4
            intWeekdayTanaKubun = intWeekdayTanaKubun4
        Case 5
            intWeekdayTanaKubun = intWeekdayTanaKubun5
        Case 6
            intWeekdayTanaKubun = intWeekdayTanaKubun6
        Case 7
            intWeekdayTanaKubun = intWeekdayTanaKubun7
        End Select
    End Property
    
    Public Property Get intBumon_FlagNoSelect()
    '************************************************************************
    '*  関数名      : Public Property Get intBumon_FlagNoSelect
    '*  機能概要    : 部門セレクトのFlagNoSelectの取得
    '*  引数        : 無し
    '*  戻り値      : 部門セレクトのFlagNoSelect
    '************************************************************************
        Select Case intTanaoroshiExecKubun
        Case P_CON_TANAOROSHI_EXEC_KUBUN_BUMON '部門単位
            intBumon_FlagNoSelect = 1
        Case P_CON_TANAOROSHI_EXEC_KUBUN_TENPO '店舗単位
            intBumon_FlagNoSelect = 0
        End Select
    End Property
    
    Public Property Get intBumon_EnableNoConfig()
    '************************************************************************
    '*  関数名      : Public Property Get intBumon_EnableNoConfig
    '*  機能概要    : 部門セレクトのEnableNoConfigの取得
    '*  引数        : 無し
    '*  戻り値      : 部門セレクトのEnableNoConfig
    '************************************************************************
        Select Case intTanaoroshiExecKubun
        Case P_CON_TANAOROSHI_EXEC_KUBUN_BUMON '部門単位
            intBumon_EnableNoConfig = 0
        Case P_CON_TANAOROSHI_EXEC_KUBUN_TENPO '店舗単位
            intBumon_EnableNoConfig = 1
        End Select
    End Property
    
    Public Property Get intBumon_OneDataAutoSelected()
    '************************************************************************
    '*  関数名      : Public Property Get intBumon_OneDataAutoSelected
    '*  機能概要    : 部門セレクトのOneDataAutoSelectedの取得
    '*  引数        : 無し
    '*  戻り値      : 部門セレクトのOneDataAutoSelected
    '************************************************************************
        Select Case intTanaoroshiExecKubun
        Case P_CON_TANAOROSHI_EXEC_KUBUN_BUMON '部門単位
            intBumon_OneDataAutoSelected = 1
        Case P_CON_TANAOROSHI_EXEC_KUBUN_TENPO '店舗単位
            intBumon_OneDataAutoSelected = 0
        End Select
    End Property
    
    Public Property Get lngHacchuBunrui_FlagNoSelect()
    '************************************************************************
    '*  関数名      : Public Property Get lngHacchuBunrui_FlagNoSelect
    '*  機能概要    : 発注分類セレクトのFlagNoSelectの取得
    '*  引数        : 無し
    '*  戻り値      : 発注分類セレクトのFlagNoSelect
    '************************************************************************
        Select Case intBunruiBetsuTanaKubun
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI
            '食材単位
            lngHacchuBunrui_FlagNoSelect = 1
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI
            '発注分類単位
            lngHacchuBunrui_FlagNoSelect = 0
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION
            'ロケーション単位
            lngHacchuBunrui_FlagNoSelect = 0
        End Select
    End Property
    
    Public Property Get lngHacchuBunrui_EnableNotIncluded()
    '************************************************************************
    '*  関数名      : Public Property Get lngHacchuBunrui_EnableNotIncluded
    '*  機能概要    : 発注分類セレクトのEnableNotIncludedの取得
    '*  引数        : 無し
    '*  戻り値      : 発注分類セレクトのEnableNotIncluded
    '************************************************************************
        Select Case intBunruiBetsuTanaKubun
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI
            '食材単位
            lngHacchuBunrui_EnableNotIncluded = 1
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI
            '発注分類単位
            lngHacchuBunrui_EnableNotIncluded = 1
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION
            'ロケーション単位
            lngHacchuBunrui_EnableNotIncluded = 0
        End Select
    End Property
    
    Public Property Get lngHacchuBunrui_EnableIncludedAny()
    '************************************************************************
    '*  関数名      : Public Property Get lngHacchuBunrui_EnableIncludedAny
    '*  機能概要    : 発注分類セレクトのEnableIncludedAnyの取得
    '*  引数        : 無し
    '*  戻り値      : 発注分類セレクトのEnableIncludedAny
    '************************************************************************
        Select Case intBunruiBetsuTanaKubun
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI
            '食材単位
            lngHacchuBunrui_EnableIncludedAny = 1
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI
            '発注分類単位
            lngHacchuBunrui_EnableIncludedAny = 0
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION
            'ロケーション単位
            lngHacchuBunrui_EnableIncludedAny = 0
        End Select
    End Property
    
    Public Property Get blnShow_idUseTanaoroshiCalendar()
    '************************************************************************
    '*  関数名      : Public Property Get blnShow_idUseTanaoroshiCalendar
    '*  機能概要    : 棚卸カレンダー使用時領域の表示可否の取得
    '*  引数        : 無し
    '*  戻り値      : 棚卸カレンダー使用時領域の表示可否
    '************************************************************************
        Select Case intTanaCalenderUseKubun
        Case P_CON_TANA_CALENDER_USE_KUBUN_NONE
            '使用しない
            blnShow_idUseTanaoroshiCalendar = False
        Case P_CON_TANA_CALENDER_USE_KUBUN_USE_KIGYO
            '使用する（企業単位）
            blnShow_idUseTanaoroshiCalendar = True
        Case P_CON_TANA_CALENDER_USE_KUBUN_USE_TENPO
            '使用する（店舗単位）
            blnShow_idUseTanaoroshiCalendar = True
        End Select
    End Property
    
    Public Property Get blnShow_idNotUseTanaoroshiCalendar()
    '************************************************************************
    '*  関数名      : Public Property Get blnShow_idNotUseTanaoroshiCalendar
    '*  機能概要    : 棚卸カレンダー未使用時領域の表示可否の取得
    '*  引数        : 無し
    '*  戻り値      : 棚卸カレンダー未使用時領域の表示可否
    '************************************************************************
        Select Case intTanaCalenderUseKubun
        Case P_CON_TANA_CALENDER_USE_KUBUN_NONE
            '使用しない
            blnShow_idNotUseTanaoroshiCalendar = True
        Case P_CON_TANA_CALENDER_USE_KUBUN_USE_KIGYO
            '使用する（企業単位）
            blnShow_idNotUseTanaoroshiCalendar = False
        Case P_CON_TANA_CALENDER_USE_KUBUN_USE_TENPO
            '使用する（店舗単位）
            blnShow_idNotUseTanaoroshiCalendar = False
        End Select
    End Property
    
    Public Property Get blnShow_idDateTanaoroshiDate()
    '************************************************************************
    '*  関数名      : Public Property Get blnShow_idDateTanaoroshiDate
    '*  機能概要    : 棚卸実施日(日)の表示可否の取得
    '*  引数        : 無し
    '*  戻り値      : 棚卸実施日(日)の表示可否
    '************************************************************************
        blnShow_idDateTanaoroshiDate = False
        Select Case intTanaCalenderUseKubun
        Case P_CON_TANA_CALENDER_USE_KUBUN_NONE
            '使用しない
            Select Case intMonthEndTanaKubun
            Case P_CON_MONTH_END_TANA_KUBUN_NONE
                '月末は棚卸しない
                blnShow_idDateTanaoroshiDate = True
            Case P_CON_MONTH_END_TANA_KUBUN_EXEC
                '月末と月末以外も棚卸する
                blnShow_idDateTanaoroshiDate = True
            Case P_CON_MONTH_END_TANA_KUBUN_EXEC_END_ONLY
                '月末のみ棚卸する
                blnShow_idDateTanaoroshiDate = False
            End Select
        End Select
    End Property
    
    Public Property Get blnShow_lblIsEndOfMonthTanaoroshi()
    '************************************************************************
    '*  関数名      : Public Property Get blnShow_lblIsEndOfMonthTanaoroshi
    '*  機能概要    : 月末の棚卸入力を行うの表示可否の取得
    '*  引数        : 無し
    '*  戻り値      : 月末の棚卸入力を行うの表示可否
    '************************************************************************
        blnShow_lblIsEndOfMonthTanaoroshi = False
        Select Case intTanaCalenderUseKubun
        Case P_CON_TANA_CALENDER_USE_KUBUN_NONE
            '使用しない
            Select Case intMonthEndTanaKubun
            Case P_CON_MONTH_END_TANA_KUBUN_NONE
                '月末は棚卸しない
                blnShow_lblIsEndOfMonthTanaoroshi = False
            Case P_CON_MONTH_END_TANA_KUBUN_EXEC
                '月末と月末以外も棚卸する
                blnShow_lblIsEndOfMonthTanaoroshi = True
            Case P_CON_MONTH_END_TANA_KUBUN_EXEC_END_ONLY
                '月末のみ棚卸する
                blnShow_lblIsEndOfMonthTanaoroshi = False
            End Select
        End Select
    End Property
    
    Public Property Get blnUseTankaTani()
    '************************************************************************
    '*  関数名      : Public Property Get blnUseTankaTani
    '*  機能概要    : 単価単位使用可否の取得
    '*  引数        : 無し
    '*  戻り値      : 単価単位使用可否
    '************************************************************************
        blnUseTankaTani = (intTankaTaniUseKubun = P_CON_TANKA_TANI_USE_KUBUN_USE)
    End Property
    
    Public Property Get strShimeYMNext()
    '************************************************************************
    '*  関数名      : Public Property Get strShimeYMNext
    '*  機能概要    : 締年月の翌月の取得
    '*  引数        : 無し
    '*  戻り値      : 締年月の翌月
    '************************************************************************
        strShimeYMNext = Left(cfFormatDateYMD(DateAdd("m", 1, strShimeYM & "/01")), 7)
    End Property
    
    Public Property Get strShimeYMNext2()
    '************************************************************************
    '*  関数名      : Public Property Get strShimeYMNext2
    '*  機能概要    : 締年月の+２か月の取得
    '*  引数        : 無し
    '*  戻り値      : 締年月の翌月
    '************************************************************************
        strShimeYMNext2 = Left(cfFormatDateYMD(DateAdd("m", 2, strShimeYM & "/01")), 7)
    End Property
    
    Public Property Get stringifyJSON()
    '************************************************************************
    '*  関数名      : Public Property Get stringifyJSON
    '*  機能概要    : JSON形式の文字列を取得する
    '*  引数        : 無し
    '*  戻り値      : JSON形式の文字列
    '*  備考        : JavaScriptで使用しない項目は省略してある
    '************************************************************************
        Dim xTmp
        xTmp = ""
        xTmp = xTmp & "{" & afWrapStr("lngKigyo")                           & ":" & afWrapVal(lngKigyo)
        xTmp = xTmp & "," & afWrapStr("strShimeYM")                         & ":" & afWrapStr(strShimeYM)
        xTmp = xTmp & "," & afWrapStr("strShimeYMNext")                     & ":" & afWrapStr(strShimeYMNext)
        xTmp = xTmp & "," & afWrapStr("intWeekdayTanaKubun1")               & ":" & afWrapVal(intWeekdayTanaKubun1)
        xTmp = xTmp & "," & afWrapStr("intWeekdayTanaKubun2")               & ":" & afWrapVal(intWeekdayTanaKubun2)
        xTmp = xTmp & "," & afWrapStr("intWeekdayTanaKubun3")               & ":" & afWrapVal(intWeekdayTanaKubun3)
        xTmp = xTmp & "," & afWrapStr("intWeekdayTanaKubun4")               & ":" & afWrapVal(intWeekdayTanaKubun4)
        xTmp = xTmp & "," & afWrapStr("intWeekdayTanaKubun5")               & ":" & afWrapVal(intWeekdayTanaKubun5)
        xTmp = xTmp & "," & afWrapStr("intWeekdayTanaKubun6")               & ":" & afWrapVal(intWeekdayTanaKubun6)
        xTmp = xTmp & "," & afWrapStr("intWeekdayTanaKubun7")               & ":" & afWrapVal(intWeekdayTanaKubun7)
        xTmp = xTmp & "," & afWrapStr("intMonthEndTanaKubun")               & ":" & afWrapVal(intMonthEndTanaKubun)
        xTmp = xTmp & "," & afWrapStr("intTanaCalenderUseKubun")            & ":" & afWrapVal(intTanaCalenderUseKubun)
        xTmp = xTmp & "," & afWrapStr("intBumon_FlagNoSelect")              & ":" & afWrapVal(intBumon_FlagNoSelect)
        xTmp = xTmp & "," & afWrapStr("intBumon_EnableNoConfig")            & ":" & afWrapVal(intBumon_EnableNoConfig)
        xTmp = xTmp & "," & afWrapStr("intBumon_OneDataAutoSelected")       & ":" & afWrapVal(intBumon_OneDataAutoSelected)
        xTmp = xTmp & "," & afWrapStr("lngHacchuBunrui_FlagNoSelect")       & ":" & afWrapVal(lngHacchuBunrui_FlagNoSelect)
        xTmp = xTmp & "," & afWrapStr("lngHacchuBunrui_EnableNotIncluded")  & ":" & afWrapVal(lngHacchuBunrui_EnableNotIncluded)
        xTmp = xTmp & "," & afWrapStr("lngHacchuBunrui_EnableIncludedAny")  & ":" & afWrapVal(lngHacchuBunrui_EnableIncludedAny)
        xTmp = xTmp & "," & afWrapStr("intBunruiBetsuTanaKubun")            & ":" & afWrapVal(intBunruiBetsuTanaKubun)
        xTmp = xTmp & "," & afWrapStr("intTanaMoneyCalcKubun")              & ":" & afWrapVal(intTanaMoneyCalcKubun)
        xTmp = xTmp & "," & afWrapStr("intWeekTanaExecKubun")               & ":" & afWrapVal(intWeekTanaExecKubun)
        xTmp = xTmp & "," & afWrapStr("intDefaultTanaDayKubun")             & ":" & afWrapVal(intDefaultTanaDayKubun)
        xTmp = xTmp & "," & afWrapStr("blnShow_idUseTanaoroshiCalendar")    & ":" & cfIIf(blnShow_idUseTanaoroshiCalendar, "true", "false")
        xTmp = xTmp & "," & afWrapStr("blnShow_idNotUseTanaoroshiCalendar") & ":" & cfIIf(blnShow_idNotUseTanaoroshiCalendar, "true", "false")
        xTmp = xTmp & "," & afWrapStr("blnShow_idDateTanaoroshiDate")       & ":" & cfIIf(blnShow_idDateTanaoroshiDate, "true", "false")
        xTmp = xTmp & "," & afWrapStr("blnShow_lblIsEndOfMonthTanaoroshi")  & ":" & cfIIf(blnShow_lblIsEndOfMonthTanaoroshi, "true", "false")
        xTmp = xTmp & "," & afWrapStr("blnShowTanaDay")                     & ":" & cfIIf(intTanaDayDisplayKubun = P_CON_TANA_DAY_DISPLAY_KUBUN_SHOW, "true", "false")
        xTmp = xTmp & "," & afWrapStr("blnHanseihinControlFlg")             & ":" & cfIIf(blnHanseihinControlFlg, "true", "false")
        xTmp = xTmp & "," & afWrapStr("blnBikoDispFlg")                     & ":" & cfIIf(blnBikoDispFlg, "true", "false")
        xTmp = xTmp & "," & afWrapStr("blnTanaorosiEndMonthFutureDayPermission")& ":" & cfIIf(blnTanaorosiEndMonthFutureDayPermission, "true", "false")
        xTmp = xTmp & "," & afWrapStr("strSystemDate")                     & ":" & afWrapStr(strSystemDate)
        xTmp = xTmp & "}"
        stringifyJSON = xTmp
    End Property
End Class
%>
