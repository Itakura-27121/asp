<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_vbs.asp
'*  機能概要    : 明細検索画面のVBScript処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
    
    '■変数宣言(検索条件・メイン)
    Dim apintExecKubun              '処理区分'
    Dim apintTargetKikanKubun       '対象期間区分'
    Dim apdateTargetGatsudo         '対象期間(月度)'
    Dim apdateTargetDate            '対象期間(年月日)'
    Dim apintTargetDays             '対象期間(日数)'
    Dim apdateCopyBaseDate          '複写元(年月日)'
    Dim apdateCopyToGatsudo         '複写先(月度)'
    Dim apdateCopyToDate            '複写先(年月日)'
    Dim aplngKigyo                  '企業名セレクトの値'
    Dim apintTenpo                  '店舗名セレクトの値'
    Dim apintBusho                  '部署名セレクトの値'
    Dim apintJugyoinKubun           '従業員区分'
    Dim apstrJugyoinCd              '従業員CD'
    Dim apintAgeKubun               '年齢区分'
    Dim apintKanrikubun1            '管理区分1'
    Dim apintKanrikubun2            '管理区分2'
    Dim apintKanrikubun3            '管理区分3'
    Dim apintInputMethod            '入力方法区分'
    Dim apintInputDirection         '入力方向切換区分'
    Dim apintInputRestTime          '休憩入力区分'
    Dim apblnShowTotalInfo          '総計情報表示制御'
    Dim apblnShowDailySum           '縦計初期表示制御'
    Dim apblnShowSumNumber          '合計シフト人数表示'
    Dim apblnShowRequiredNumber     '必要合計人数表示'
    Dim apblnShowSumHour            '合計シフト時間表示'
    Dim apblnCalculateTiming        '労働時間再計算実施'
    Dim apintDispTypeCopyTo         '複写先表示内容'
    Dim apintSortOrder              '表示順'
    '■変数宣言(検索条件・従属)
    Dim apdateTargetKikanFrom       '対象期間(From)'
    Dim apdateTargetKikanTo         '対象期間(To)'
    Dim apdateCopyBaseGatsudo       '複写元(月度)'
    Dim apdateGatsudo_Zenshu        '月度開始日前週日'
    Dim apdateGatsudo_Toushu        '月度開始日当週日'
    Dim apintTenpoCd                '店舗CD'
    
    '■変数宣言(基本必須)
    Dim apRequestDataMap            'パラメータリスト取得用'
    Dim apPageMoveUtil              '画面遷移用'
    Dim apintPageMove               '画面遷移モード'
    
    
    '■変数宣言(その他)
    Dim apintWorkKubunCnt           '勤務区分件数'
    Dim aparrWorkKubunTbl()         '勤務区分リスト'
    Dim apstrKitenDay               '基点日
    Dim apstrGatsudo                '月度(当月度)
    Dim apstrEndDay                 '月度終了日
    Dim apdateTodayDate             'システム日付'
    Dim apstrNextGatsudo            '翌月度'
    Dim apdateBeginDateNextGatsudo  '翌月度開始日'
    Dim apintShimeDay               '[M_勤怠基本].[締日]'
    Dim apintGatsudoFlg             '[M_勤怠基本].[月度ﾌﾗｸﾞ]'
    Dim apintShimeDay_PA            '[M_勤怠基本].[締日PA]'
    Dim apintGatsudoFlg_PA          '[M_勤怠基本].[月度ﾌﾗｸﾞPA]'
    Dim apintWorkMarumeMinute       '[M_勤怠基本].[出勤時間]'
    Dim apintLeaveMarumeMinute      '[M_勤怠基本].[退勤時間]'
    Dim apintRestMarumeMinute       '[M_勤怠基本].[休憩時間]'
    Dim apstrShiftBeginTime         '[M_ｼﾌﾄ基本].[開始時間]'
    Dim apblnSingleSetting          '月度開始日算出用の勤怠基本マスタ設定が社員とPAで単一か否か'
    Dim apintEditableType           '画面表示'
    Dim apblnEnableLinkTEF060       'tef060への画面遷移可否'
    Dim apintMaxCellHeight          'セル高さ最大値'
    Dim apintTotalCellHeight        'セル高さ合計'

    Dim apintTimeDisp               '[M_勤怠基本].[時間表示方法](1:10進/2:60進)
    Dim apintFlagManageBusho        '[M_勤怠基本].[部署管理単位](0:企業単位/1:店舗単位)
    
    Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

    
    '■変数宣言(ajax処理用)
    Dim apintResultCode             '結果コード'
    Dim apstrWorkCreateDate         'ワーク作成日時
    Dim apstrLastUpdateDate         '前回更新日付'
    Dim apintPatternCnt             'パターンリスト件数'
    Dim aparrPatternTbl()           'パターンリスト'
    Dim apintTimeZoneCnt            '時間帯リスト件数'
    Dim aparrTimeZoneTbl()          '時間帯リスト'
    Dim apintDateCnt                '年月日データリスト件数'
    Dim aparrDateTbl()              '年月日データリスト'
    Dim aparrJugyoinColumnCnt       '従業員表示項目リスト件数
    Dim aparrJugyoinColumnTbl()     '従業員表示項目リスト(M_ｼﾌﾄ入力項目設定.項目CD)
    Dim apintJugyoinCnt             '従業員データリスト件数'
    Dim aparrJugyoinTbl()           '従業員データリスト
    Dim aparrJugyoinDayTbl()        'シフトパターンデータリスト'
    Dim apdicJugyoinDayOuenTbl      '応援シフトデータディクショナリ'
    Dim aparrCountShiftCopyBaseTbl()'複写元合計シフト人数のカウントリスト'
    Dim aparrRequiredNumberTbl()    '必要合計人数のカウントリスト'
    Dim apstrTotalWorkTime          '総労働時間（ｈ）
    Dim apstrTotalShiftJinkenHi     'シフト人件費
    Dim apstrRateOfShiftJinkenHi    'シフト人件費率（％）
    
    '■定数（aparrJugyoinColumnTbl用）
    Const P_CON_JUGYOIN_COL_JUGYOIN_KUBUN   = 10     '従業員区分
    Const P_CON_JUGYOIN_COL_JUGYOIN_CODE    = 15     '従業員CD
    Const P_CON_JUGYOIN_COL_JUGYOIN_NAME    = 20     '氏名
    Const P_CON_JUGYOIN_COL_NENSHOSHA       = 25     '年少者
    Const P_CON_JUGYOIN_COL_KANRI_KUBUN     = 30     '管理区分
    Const P_CON_JUGYOIN_COL_SHIFT_RANK      = 35     'ランク
    Const P_CON_JUGYOIN_COL_HYOUKA          = 40     '評価
    Const P_CON_JUGYOIN_COL_WORK_TIME       = 55     '労働

    
    '■定数（aparrJugyoinTblのINDEX）
    Const P_CON_JUGYOIN_CODE            = 0     '社員CD
    Const P_CON_JUGYOIN_NAME            = 1     '氏名
    Const P_CON_JUGYOIN_KUBUN_NAME      = 2     '社員区分名
    Const P_CON_JUGYOIN_NENSHOSHA       = 3     '年少者
    Const P_CON_JUGYOIN_KANRI_KUBUN_1   = 4     '管理区分名称1
    Const P_CON_JUGYOIN_KANRI_KUBUN_2   = 5     '管理区分名称2
    Const P_CON_JUGYOIN_KANRI_KUBUN_3   = 6     '管理区分名称3
    Const P_CON_JUGYOIN_SHIFT_RANK      = 7     'ランク
    Const P_CON_JUGYOIN_HYOUKA          = 8     '評価
    Const P_CON_JUGYOIN_WORK_TIME       = 9     '労働時間
    Const P_CON_JUGYOIN_OUEN_FLAG       = 10    '応援フラグ(従業員が応援入のみの場合に1)
    Const P_CON_JUGYOIN_OFFSET          = 11
    Const P_CON_JUGYOIN_MAX             = 90
    
    '■定数（aparrJugyoinDayTblのINDEX）
    Const P_CON_IDX_SHAIN_CD                = 0     '社員CD
    Const P_CON_IDX_DATE                    = 1     '年月日
    Const P_CON_IDX_WORK_KUBUN              = 2     '勤務区分
    Const P_CON_IDX_PATTERN_CD              = 3     'パターンCD
    Const P_CON_IDX_WORKTIME_F              = 4     '開始時刻
    Const P_CON_IDX_WORKTIME_T              = 5     '終了時刻
    Const P_CON_IDX_RESTTIME1_F             = 6     '休憩開始時刻1
    Const P_CON_IDX_RESTTIME1_T             = 7     '休憩終了時刻1
    Const P_CON_IDX_RESTTIME2_F             = 8     '休憩開始時刻2
    Const P_CON_IDX_RESTTIME2_T             = 9     '休憩終了時刻2
    Const P_CON_IDX_RESTTIME3_F             = 10    '休憩開始時刻3
    Const P_CON_IDX_RESTTIME3_T             = 11    '休憩終了時刻3
    Const P_CON_IDX_WORK_TIME               = 12    '労働時間
    Const P_CON_IDX_APPLY_KUBUN             = 13    '申請区分（0:なし、1:勤務:○、2:休暇:×、3:オマカセ:任）
    Const P_CON_IDX_APPLY_SYMBOL            = 14    '申請記号（なし、○、×、任）
    Const P_CON_IDX_SETTING_KUBUN           = 15    '設定区分（1:勤務設定・申請データ・複写、1:入力データ、2:未更新データ、3:応援）
    Const P_CON_IDX_SETTING_CLASS           = 16    '設定class
    Const P_CON_IDX_OUEN_FLAG               = 17    '応援フラグ(該当年月日の従業員の所属が一致しない場合に1)
    Const P_CON_IDX_WORK_KUBUN_NAME         = 18    '勤務区分名称
    Const P_CON_IDX_REGISTED_WORK_KUBUN     = 19    '（登録情報）勤務区分
    Const P_CON_IDX_REGISTED_PATTERN_CD     = 20    '（登録情報）パターンCD
    Const P_CON_IDX_REGISTED_WORKTIME_F     = 21    '（登録情報）開始時刻
    Const P_CON_IDX_REGISTED_WORKTIME_T     = 22    '（登録情報）終了時刻
    Const P_CON_IDX_REGISTED_RESTTIME1_F    = 23    '（登録情報）休憩開始時刻1
    Const P_CON_IDX_REGISTED_RESTTIME1_T    = 24    '（登録情報）休憩終了時刻1
    Const P_CON_IDX_REGISTED_RESTTIME2_F    = 25    '（登録情報）休憩開始時刻2
    Const P_CON_IDX_REGISTED_RESTTIME2_T    = 26    '（登録情報）休憩終了時刻2
    Const P_CON_IDX_REGISTED_RESTTIME3_F    = 27    '（登録情報）休憩開始時刻3
    Const P_CON_IDX_REGISTED_RESTTIME3_T    = 28    '（登録情報）休憩終了時刻3
    Const P_CON_IDX_APPLY_COUNT             = 29    '（申請情報）申請数
    Const P_CON_IDX_APPLY_WORKKUBUN         = 30    '（申請情報）勤務区分
    Const P_CON_IDX_APPLY_DELEGATEFLG       = 31    '（申請情報）出勤OKﾌﾗｸﾞ
    Const P_CON_IDX_APPLY_WORKTIME_F        = 32    '（申請情報）開始時刻
    Const P_CON_IDX_APPLY_WORKTIME_T        = 33    '（申請情報）終了時刻
    Const P_CON_IDX_MAX                     = 33
    
    '■定数（apdicJugyoinDayOuenTblの値の配列用のINDEX）
    Const P_CON_OUEN_TENPO_CODE             = 0     '店舗CD
    Const P_CON_OUEN_BUSHO_CODE             = 1     '部署CD
    Const P_CON_OUEN_TENPO_NAME             = 2     '店舗名称
    Const P_CON_OUEN_BUSHO_NAME             = 3     '部署名称
    Const P_CON_OUEN_WORK_TIME_F            = 4     '出勤時間
    Const P_CON_OUEN_WORK_TIME_T            = 5     '退勤時間
    Const P_CON_OUEN_IDX_MAX                = 5

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
    
    apdateTodayDate = cfFormatDateYMD(Now)
    
    '--------------------------------------------------
    '【tef210】月度関連情報を取得
    '--------------------------------------------------
    '勤怠基本情報を取得(apintShimeDay・apintGatsudoFlg・apintShimeDay_PA・apintGatsudoFlg_PAに取得)
    If Not(afGetKintaiKihon(aplngLogonKigyoCd, apintLogonTenpoCd)) Then
        apintDefault_ErrCd = 3
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(apdateTodayDate, apintShimeDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintShimeDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '翌月度・翌月度開始日を取得
    Call csGetGetudo(cfFormatDateYMD(DateAdd("m", 1, Now)), apintShimeDay, apintGatsudoFlg, apstrNextGatsudo)
    Call csGetGetudoDate(apstrNextGatsudo, apintShimeDay, apintGatsudoFlg, apdateBeginDateNextGatsudo, apstrEndDay)
    '月度開始日前週日・月度開始日当週日を取得
    apdateGatsudo_Toushu = apstrKitenDay
    Do While Weekday(apdateGatsudo_Toushu) <> Weekday(apdateBeginDateNextGatsudo)
        apdateGatsudo_Toushu = DateAdd("d", 1, apdateGatsudo_Toushu)
    Loop
    apdateGatsudo_Zenshu = cfFormatDateYMD(DateAdd("ww", -1, apdateGatsudo_Toushu))
    
    '--------------------------------------------------
    '変数初期化処理(Cookie or 規定値)
    '--------------------------------------------------
    apintExecKubun          = P_CON_EXEC_KUBUN_NORMAL
    apintTargetKikanKubun   = csLoadCookieInt("intTargetKikanKubun", P_CON_KIKAN_KUBUN_GATSUDO)
    apdateTargetGatsudo     = apstrGatsudo                      'システム日の当月度'
    apdateTargetDate        = apdateTodayDate                   'システム日'
    apintTargetDays         = cfGetDaysInMonth(apdateTodayDate) 'システム日の月末日付'
    apdateCopyBaseGatsudo   = apstrGatsudo                      'システム日の当月度'
    apdateCopyBaseDate      = apdateGatsudo_Zenshu              '月度開始日前週日
    apdateCopyToGatsudo     = apstrNextGatsudo                  '翌月度'
    apdateCopyToDate        = apdateBeginDateNextGatsudo        '翌月度開始日'
    aplngKigyo              = aplngLogonKigyoCd
    apintTenpo              = 0
    apintBusho              = 0
    apintJugyoinKubun       = csLoadCookieInt("intJugyoinKubun", P_CON_JUGYOIN_KUBUN_ALL)
    apstrJugyoinCd          = ""
    apintAgeKubun           = csLoadCookieInt("intAgeKubun", P_CON_AGE_KUBUN_ALL)
    apintKanrikubun1        = 0
    apintKanrikubun2        = 0
    apintKanrikubun3        = 0
    apintInputMethod        = csLoadCookieInt("intInputMethod", P_CON_INPUT_METHOD_SHIFT_PATTERN)
    apintInputDirection     = csLoadCookieInt("intInputDirection", P_CON_INPUT_DIRECTION_VERTICAL)
    apintInputRestTime      = csLoadCookieInt("intInputRestTime", P_CON_INPUT_REST_TIME_NONE)
    apblnShowTotalInfo      = (csLoadCookie("blnShowTotalInfo", "0") = "1")
    apblnShowDailySum       = (csLoadCookie("blnShowDailySum", "0") = "1")
    apblnShowSumNumber      = (csLoadCookie("blnShowSumNumber", "1") = "1")
    apblnShowRequiredNumber = (csLoadCookie("blnShowRequiredNumber", "0") = "1")
    apblnShowSumHour        = (csLoadCookie("blnShowSumHour", "0") = "1")
    apblnCalculateTiming    = (csLoadCookie("blnCalculateTiming", "0") = "1")
    apintDispTypeCopyTo     = csLoadCookieInt("intDispTypeCopyTo", P_CON_DISP_TYPE_COPYTO_MOTO)
    apintSortOrder          = csLoadCookieInt("intSortOrder", P_CON_SORT_ORDER_PATTERN)
    
    
    '--------------------------------------------------
    '画面遷移関連処理
    '--------------------------------------------------
    apintPageMove = apRequestDataMap.GetInt("hidPageMove", 0)
    Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "apintPageMove=" & apintPageMove, apblnConst_DebugMode)
    Select Case apintPageMove
    Case 1
        '画面遷移してきた
        Call csWriteAccessLog("期間シフト入力")  'データ取得時アクセスログの出力
        '★Requestからデータを取得する
        apintExecKubun          = apRequestDataMap.GetInt("intExecKubun", apintExecKubun)
        apintTargetKikanKubun   = apRequestDataMap.GetInt("intTargetKikanKubun", apintTargetKikanKubun)
        apdateTargetGatsudo     = apRequestDataMap.GetStrNullToDefault("dateTargetGatsudo", apdateTargetGatsudo)
        apdateTargetDate        = apRequestDataMap.GetStrNullToDefault("dateTargetDate", apdateTargetDate)
        apintTargetDays         = apRequestDataMap.GetInt("intTargetDays", apintTargetDays)
        apdateCopyBaseDate      = apRequestDataMap.GetStrNullToDefault("dateCopyBaseDate", apdateCopyBaseDate)
        apdateCopyToGatsudo     = apRequestDataMap.GetStrNullToDefault("dateCopyToGatsudo", apdateCopyToGatsudo)
        apdateCopyToDate        = apRequestDataMap.GetStrNullToDefault("dateCopyToDate", apdateCopyToDate)
        aplngKigyo              = apRequestDataMap.GetLng("lngKigyo", aplngKigyo)
        apintTenpo              = apRequestDataMap.GetInt("intTenpo", apintTenpo)
        apintBusho              = apRequestDataMap.GetInt("intBusho", apintBusho)
        apintJugyoinKubun       = apRequestDataMap.GetInt("intJugyoinKubun", apintJugyoinKubun)
        apstrJugyoinCd          = apRequestDataMap.GetStrNullToDefault("strJugyoinCd", apstrJugyoinCd)
        apintAgeKubun           = apRequestDataMap.GetInt("intAgeKubun", apintAgeKubun)
        apintKanrikubun1        = apRequestDataMap.GetInt("intKanrikubun1", apintKanrikubun1)
        apintKanrikubun2        = apRequestDataMap.GetInt("intKanrikubun2", apintKanrikubun2)
        apintKanrikubun3        = apRequestDataMap.GetInt("intKanrikubun3", apintKanrikubun3)
        apintInputMethod        = apRequestDataMap.GetInt("intInputMethod", apintInputMethod)
        apintInputDirection     = apRequestDataMap.GetInt("intInputDirection", apintInputDirection)
        apintInputRestTime      = apRequestDataMap.GetInt("intInputRestTime", apintInputRestTime)
        apblnShowTotalInfo      = apRequestDataMap.GetBoolNullToDefault("blnShowTotalInfo", apblnShowTotalInfo)
        apblnShowDailySum       = apRequestDataMap.GetBoolNullToDefault("blnShowDailySum", apblnShowDailySum)
        apblnShowSumNumber      = apRequestDataMap.GetBoolNullToDefault("blnShowSumNumber", apblnShowSumNumber)
        apblnShowRequiredNumber = apRequestDataMap.GetBoolNullToDefault("blnShowRequiredNumber", apblnShowRequiredNumber)
        apblnShowSumHour        = apRequestDataMap.GetBoolNullToDefault("blnShowSumHour", apblnShowSumHour)
        apblnCalculateTiming    = apRequestDataMap.GetBoolNullToDefault("blnCalculateTiming", apblnCalculateTiming)
        apintDispTypeCopyTo     = apRequestDataMap.GetInt("intDispTypeCopyTo", apintDispTypeCopyTo)
        apintSortOrder          = apRequestDataMap.GetInt("intSortOrder", apintSortOrder)
    Case 2
        '戻るボタンによる遷移
        Call csWriteAccessLog("期間シフト入力")  'データ取得時アクセスログの出力
        '★PageMoveUtilからデータを取得する
        Call apPageMoveUtil.SetStringPageInfo(Request("hidBackInfo"))
        apintExecKubun          = apPageMoveUtil.GetInt("intExecKubun", apintExecKubun)
        apintTargetKikanKubun   = apPageMoveUtil.GetInt("intTargetKikanKubun", apintTargetKikanKubun)
        apdateTargetGatsudo     = apPageMoveUtil.GetStrNullToDefault("dateTargetGatsudo", apdateTargetGatsudo)
        apdateTargetDate        = apPageMoveUtil.GetStrNullToDefault("dateTargetDate", apdateTargetDate)
        apintTargetDays         = apPageMoveUtil.GetInt("intTargetDays", apintTargetDays)
        apdateCopyBaseDate      = apPageMoveUtil.GetStrNullToDefault("dateCopyBaseDate", apdateCopyBaseDate)
        apdateCopyToGatsudo     = apPageMoveUtil.GetStrNullToDefault("dateCopyToGatsudo", apdateCopyToGatsudo)
        apdateCopyToDate        = apPageMoveUtil.GetStrNullToDefault("dateCopyToDate", apdateCopyToDate)
        aplngKigyo              = apPageMoveUtil.GetLng("lngKigyo", aplngKigyo)
        apintTenpo              = apPageMoveUtil.GetInt("intTenpo", apintTenpo)
        apintBusho              = apPageMoveUtil.GetInt("intBusho", apintBusho)
        apintJugyoinKubun       = apPageMoveUtil.GetInt("intJugyoinKubun", apintJugyoinKubun)
        apstrJugyoinCd          = apPageMoveUtil.GetStrNullToDefault("strJugyoinCd", apstrJugyoinCd)
        apintAgeKubun           = apPageMoveUtil.GetInt("intAgeKubun", apintAgeKubun)
        apintKanrikubun1        = apPageMoveUtil.GetInt("intKanrikubun1", apintKanrikubun1)
        apintKanrikubun2        = apPageMoveUtil.GetInt("intKanrikubun2", apintKanrikubun2)
        apintKanrikubun3        = apPageMoveUtil.GetInt("intKanrikubun3", apintKanrikubun3)
        apintInputMethod        = apPageMoveUtil.GetInt("intInputMethod", apintInputMethod)
        apintInputDirection     = apPageMoveUtil.GetInt("intInputDirection", apintInputDirection)
        apintInputRestTime      = apPageMoveUtil.GetInt("intInputRestTime", apintInputRestTime)
        apblnShowTotalInfo      = apPageMoveUtil.GetBoolNullToDefault("blnShowTotalInfo", apblnShowTotalInfo)
        apblnShowDailySum       = apPageMoveUtil.GetBoolNullToDefault("blnShowDailySum", apblnShowDailySum)
        apblnShowSumNumber      = apPageMoveUtil.GetBoolNullToDefault("blnShowSumNumber", apblnShowSumNumber)
        apblnShowRequiredNumber = apPageMoveUtil.GetBoolNullToDefault("blnShowRequiredNumber", apblnShowRequiredNumber)
        apblnShowSumHour        = apPageMoveUtil.GetBoolNullToDefault("blnShowSumHour", apblnShowSumHour)
        apblnCalculateTiming    = apPageMoveUtil.GetBoolNullToDefault("blnCalculateTiming", apblnCalculateTiming)
        apintDispTypeCopyTo     = apPageMoveUtil.GetInt("intDispTypeCopyTo", apintDispTypeCopyTo)
        apintSortOrder          = apPageMoveUtil.GetInt("intSortOrder", apintSortOrder)
    End Select
    If apblnIsTenpo Then
        apintTenpo          = afGetLoginTenpoIdx()
    End If
    '★画面遷移時戻ってくるためにPageMoveUtilにデータを設定する
    Call apPageMoveUtil.SetItem("intExecKubun", apintExecKubun)
    Call apPageMoveUtil.SetItem("intTargetKikanKubun", apintTargetKikanKubun)
    Call apPageMoveUtil.SetItem("dateTargetGatsudo", apdateTargetGatsudo)
    Call apPageMoveUtil.SetItem("dateTargetDate", apdateTargetDate)
    Call apPageMoveUtil.SetItem("intTargetDays", apintTargetDays)
    Call apPageMoveUtil.SetItem("dateCopyBaseDate", apdateCopyBaseDate)
    Call apPageMoveUtil.SetItem("dateCopyToGatsudo", apdateCopyToGatsudo)
    Call apPageMoveUtil.SetItem("dateCopyToDate", apdateCopyToDate)
    Call apPageMoveUtil.SetItem("lngKigyo", aplngKigyo)
    Call apPageMoveUtil.SetItem("intTenpo", apintTenpo)
    Call apPageMoveUtil.SetItem("intBusho", apintBusho)
    Call apPageMoveUtil.SetItem("intJugyoinKubun", apintJugyoinKubun)
    Call apPageMoveUtil.SetItem("strJugyoinCd", apstrJugyoinCd)
    Call apPageMoveUtil.SetItem("intAgeKubun", apintAgeKubun)
    Call apPageMoveUtil.SetItem("intKanrikubun1", apintKanrikubun1)
    Call apPageMoveUtil.SetItem("intKanrikubun2", apintKanrikubun2)
    Call apPageMoveUtil.SetItem("intKanrikubun3", apintKanrikubun3)
    Call apPageMoveUtil.SetItem("intInputMethod", apintInputMethod)
    Call apPageMoveUtil.SetItem("intInputDirection", apintInputDirection)
    Call apPageMoveUtil.SetItem("intInputRestTime", apintInputRestTime)
    Call apPageMoveUtil.SetBoolItem("blnShowTotalInfo", apblnShowTotalInfo)
    Call apPageMoveUtil.SetBoolItem("blnShowDailySum", apblnShowDailySum)
    Call apPageMoveUtil.SetBoolItem("blnShowSumNumber", apblnShowSumNumber)
    Call apPageMoveUtil.SetBoolItem("blnShowRequiredNumber", apblnShowRequiredNumber)
    Call apPageMoveUtil.SetBoolItem("blnShowSumHour", apblnShowSumHour)
    Call apPageMoveUtil.SetBoolItem("blnCalculateTiming", apblnCalculateTiming)
    Call apPageMoveUtil.SetItem("intDispTypeCopyTo", apintDispTypeCopyTo)
    Call apPageMoveUtil.SetItem("intSortOrder", apintSortOrder)
    Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "apPageMoveUtil.GetStringPageInfo()=" & apPageMoveUtil.GetStringPageInfo(), apblnConst_DebugMode)
    
    '--------------------------------------------------
    '従属変数初期化処理
    '--------------------------------------------------
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY And apintTargetKikanKubun = P_CON_KIKAN_KUBUN_GATSUDO Then
        '複写元(月度)・月度開始日前週日・月度開始日当週日を算出する
        Call asCaluculateBaseDateToBaseGatsudo(apdateCopyBaseDate, apdateCopyToGatsudo, apdateCopyBaseGatsudo, apdateGatsudo_Zenshu, apdateGatsudo_Toushu)
        Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "apdateCopyBaseGatsudo=" & apdateCopyBaseGatsudo, apblnConst_DebugMode)
        Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "apdateGatsudo_Zenshu=" & apdateGatsudo_Zenshu, apblnConst_DebugMode)
        Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "apdateGatsudo_Toushu=" & apdateGatsudo_Toushu, apblnConst_DebugMode)
    End If
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    '【tef210】勤怠基本勤務区分設定
    '--------------------------------------------------
    '勤怠基本勤務区分設定を取得(apintWorkKubunCnt, aparrWorkKubunTblに取得)
    If Not(afGetWorkKubun(aplngLogonKigyoCd, apintLogonTenpoCd)) Then
        apintDefault_ErrCd = 4
        Exit Sub
    End If
    
    '--------------------------------------------------
    '【tef210】セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintDefault_ErrCd = 2
        Exit Sub
    End If
    
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode, apblnOnlyKigyoBusho) Then
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apintPageMove > 0 Then
        apstrWorkCreateDate = cfSetDatetime()
        apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        Call asMain_MeisaiSearch()
    End If

End Sub


Function afGetLoginTenpoIdx()
'************************************************************************
'*  関数名      : Function afGetLoginTenpoIdx
'*  機能概要    : ログイン店舗の店舗INDEXを取得
'*  引数        : 無し
'*  戻り値      : ログイン店舗の店舗INDEX
'*  備考        :
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    
    afGetLoginTenpoIdx = 0
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.表示順"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, xParameterList)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.企業CD = ?"
    xSql = xSql & " AND TMP.店舗CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0) '店舗CD:Numeric(4, 0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetLoginTenpoIdx(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case Else
        'SQL_SUCCESS
        afGetLoginTenpoIdx = cfTryCLng(xTemp, 0)
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asCaluculateBaseDateToBaseGatsudo(ByVal vdateCopyBaseDate, ByVal vdateCopyToGatsudo, ByRef rdateCopyBaseGatsudo, ByRef rdateGatsudo_Zenshu, ByRef rdateGatsudo_Toushu)
'************************************************************************
'*  関数名      : Sub asCaluculateBaseDateToBaseGatsudo
'*  機能概要    : 複写元(月度)・月度開始日前週日・月度開始日当週日を算出する
'*  引数        : ByVal vdateCopyBaseDate    : 複写元(年月日)
'*              : ByVal vdateCopyToGatsudo   : 複写先(月度)
'*              : ByRef rdateCopyBaseGatsudo : 複写先(月度)
'*              : ByRef rdateGatsudo_Zenshu  : 月度開始日前週日
'*              : ByRef rdateGatsudo_Toushu  : 月度開始日当週日
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xTempGatsudo
    Dim xTempNextGatsudo
    Dim xTempDateF
    Dim xTempDateT
    Dim xTempWeekday
    Dim xTempToushu
    Dim xTempZenshu
    
    Call csGetGetudoDate(vdateCopyToGatsudo, apintShimeDay, apintGatsudoFlg, xTempDateF, xTempDateT)
    xTempWeekday = Weekday(xTempDateF)
    
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY And apintTargetKikanKubun = P_CON_KIKAN_KUBUN_GATSUDO Then
        '複写元(年月日)の月度・月度開始日前週日・月度開始日当週日を算出する
        Call csGetGetudo(vdateCopyBaseDate, apintShimeDay, apintGatsudoFlg, xTempGatsudo)
        Call csGetGetudoDate(xTempGatsudo, apintShimeDay, apintGatsudoFlg, xTempDateF, xTempDateT)
        xTempToushu = xTempDateF
        Do While Weekday(xTempToushu) <> xTempWeekday
            xTempToushu = DateAdd("d", 1, xTempToushu)
        Loop
        xTempZenshu = cfFormatDateYMD(DateAdd("ww", -1, xTempToushu))
        If vdateCopyBaseDate = cfFormatDateYMD(xTempToushu) Then
            'この月度でOK
            rdateCopyBaseGatsudo = xTempGatsudo
            rdateGatsudo_Zenshu  = xTempZenshu
            rdateGatsudo_Toushu  = xTempToushu
            Exit Sub
        End If
        
        '翌月度ではないか？
        xTempGatsudo = Left(cfFormatDateYMD(DateAdd("m", 1, xTempGatsudo & "/01")), 7)
        Call csGetGetudoDate(xTempGatsudo, apintShimeDay, apintGatsudoFlg, xTempDateF, xTempDateT)
        xTempToushu = xTempDateF
        Do While Weekday(xTempToushu) <> xTempWeekday
            xTempToushu = DateAdd("d", 1, xTempToushu)
        Loop
        xTempZenshu = cfFormatDateYMD(DateAdd("ww", -1, xTempToushu))
        If vdateCopyBaseDate = cfFormatDateYMD(xTempZenshu) Then
            'この月度でOK
            rdateCopyBaseGatsudo = xTempGatsudo
            rdateGatsudo_Zenshu  = xTempZenshu
            rdateGatsudo_Toushu  = xTempToushu
            Exit Sub
        End If
    End If
    
End Sub


Function afGetKintaiKigyoCd(ByVal vlngKigyoCd, ByVal vintTenpoCd, ByRef rKintaiKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKintaiKigyoCd
'*  機能概要    : 勤怠マスタ取得用の企業CDを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(IN)
'*              : ByVal vintTenpoCd    : 店舗CD(IN)
'*              : ByRef rKintaiKigyoCd : 企業CD(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetKintaiKigyoCd = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CASE WHEN [M_店舗].[真FC区分] = 1 AND ISNULL([M_企業修正].[ＦＣ店舗設定], 0) = 1 THEN [M_店舗].[FCｵｰﾅｰ企業CD] ELSE [M_店舗].[企業CD] END AS 勤怠企業CD"
    xSql = xSql & " FROM [M_店舗]"
    xSql = xSql & " LEFT JOIN [M_企業修正]"
    xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, rKintaiKigyoCd, "afGetKintaiKigyoCd(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetKintaiKigyoCd(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        rKintaiKigyoCd = CLng(rKintaiKigyoCd)
        afGetKintaiKigyoCd = True
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetKintaiKihon(ByVal vlngKigyoCd, ByVal vintTenpoCd)
'************************************************************************
'*  関数名      : Function afGetKintaiKihon
'*  機能概要    : 勤怠基本情報を取得
'*  引数        : ByVal vlngKigyoCd  : 企業CD(IN)
'*              : ByVal vintTenpoCd  : 店舗CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.02  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetKintaiKihon = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " [締日]"
    xSql = xSql & ",[月度ﾌﾗｸﾞ]"
    xSql = xSql & ",[締日PA]"
    xSql = xSql & ",[月度ﾌﾗｸﾞPA]"
    xSql = xSql & ",[出勤時間まるめ分]"
    xSql = xSql & ",[退勤時間まるめ分]"
    xSql = xSql & ",[休憩時間まるめ分]"
    xSql = xSql & ",[開始時間]"
    xSql = xSql & ",[時間表示方法]"
    xSql = xSql & ",[部署管理単位]"
    xSql = xSql & " FROM [VM_店舗別勤怠設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)           '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)           '店舗CD:Numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKintaiKihon(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetKintaiKihon(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
        apintShimeDay           = CLng(xTempTbl(0,0))
        apintGatsudoFlg         = CLng(xTempTbl(1,0))
        apintShimeDay_PA        = CLng(xTempTbl(2,0))
        apintGatsudoFlg_PA      = CLng(xTempTbl(3,0))
        apintWorkMarumeMinute   = cfTryCLng(xTempTbl(4,0), 1)
        apintLeaveMarumeMinute  = cfTryCLng(xTempTbl(5,0), 1)
        apintRestMarumeMinute   = cfTryCLng(xTempTbl(6,0), 1)
        apstrShiftBeginTime     = cfNullToDefault(cfTryCStr(xTempTbl(7,0)), "00:00")
        apintTimeDisp           = cfTryCLng(xTempTbl(8,0), P_CON_TIMEDISP_10)
        apintFlagManageBusho    = cfTryCLng(xTempTbl(9,0), P_CON_BUSHO_MANAGE_FLAG_KIGYO)
      
        apstrShiftBeginTime     = Left(apstrShiftBeginTime, 2) & ":00"
        apblnSingleSetting      = "false"
        If apintShimeDay = apintShimeDay_PA Then
            If apintShimeDay = 99 Or (apintGatsudoFlg = apintGatsudoFlg_PA) Then
                apblnSingleSetting = "true"
            End If
        End If
        afGetKintaiKihon = True
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetWorkKubun(ByVal vlngKigyoCd, ByVal vintTenpoCd)
'************************************************************************
'*  関数名      : Function afGetWorkKubun
'*  機能概要    : 勤怠基本勤務区分設定を取得
'*  引数        : ByVal vlngKigyoCd  : 企業CD(IN)
'*              : ByVal vintTenpoCd  : 店舗CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetWorkKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [区分]"
    xSql = xSql & ",[名称]"
    xSql = xSql & ",[種別]"
    xSql = xSql & " FROM [VM_勤怠基本勤務区分設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)           '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)           '店舗CD:Numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintWorkKubunCnt, aparrWorkKubunTbl, "afGetWorkKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetWorkKubun(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
        afGetWorkKubun = True
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetTimeZoneList(ByRef rListCnt, ByRef rListTbl)
'************************************************************************
'*  関数名      : Function afGetTimeZoneList
'*  機能概要    : 時間帯リストを取得
'*  引数        : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByRef rListTbl：リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 (関数のファイル移動) by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xKigyoCd
    Dim xTempCnt
    Dim xTempTbl()
    Dim xTimeZone
    Dim xTime_F
    Dim xTime_T
    Dim xIdx
    
    afGetTimeZoneList = False
    
    If Not (afGetKintaiKigyoCd(aplngKigyo, apintTenpoCd, xKigyoCd)) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    rListCnt = 0
    Erase rListTbl
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    '・店舗単位設定
    xSql = xSql & "SELECT"
    xSql = xSql & " "
    For xIdx = 1 To 10
        If xIdx > 1 Then
            xSql = xSql & ","
        End If
        xSql = xSql & "ISNULL(時間帯設定.時間帯略称" & xIdx & ", CONVERT(VARCHAR(4), 時間帯設定.時間帯名称" & xIdx & "))"
        xSql = xSql & " + '(' + 時間帯設定.開始時刻" & xIdx & " + '～' + 時間帯設定.終了時刻" & xIdx & " + ')' AS 時間帯"
        xSql = xSql & ",時間帯設定.開始時刻" & xIdx
        xSql = xSql & ",時間帯設定.終了時刻" & xIdx
    Next
    xSql = xSql & " FROM"
    '・店舗単位設定
    xSql = xSql & "(SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    If aplngKigyo <> xKigyoCd Then
        '…UNION…
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        '・FC企業単位設定
        xSql = xSql & "SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)              '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [業態CD] = 0"
        xSql = xSql & " AND [店舗CD] = 0"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [業態CD] = 0"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
        xSql = xSql & ")"
    End If
    '…UNION…
    xSql = xSql & " "
    xSql = xSql & "UNION ALL"
    xSql = xSql & " "
    '・業態単位設定
    xSql = xSql & "SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = (SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ?)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [店舗CD] = 0"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & ")"
    If aplngKigyo <> xKigyoCd Then
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)              '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [業態CD] = 0"
        xSql = xSql & " AND [店舗CD] = 0"
        xSql = xSql & ")"
    End If
   '…UNION…
    xSql = xSql & " "
    xSql = xSql & "UNION"
    xSql = xSql & " "
    '・企業単位設定
    xSql = xSql & "SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = 0"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = 0"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & ")"
    If aplngKigyo <> xKigyoCd Then
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)              '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [業態CD] = 0"
        xSql = xSql & " AND [店舗CD] = 0"
        xSql = xSql & ")"
    End If
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_勤怠ｼﾌﾄ時間帯設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [業態CD] = (SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ?)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)                '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [店舗CD] = 0"
    xSql = xSql & ")"
    xSql = xSql & ") AS 時間帯設定"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTimeZoneList(pdf_ter220_1_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetTimeZoneList(pdf_ter220_1_ajax.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
        For xIdx = 0 To 9
            xTimeZone = CStr(xTempTbl(xIdx * 3,     0))
            xTime_F   = CStr(xTempTbl(xIdx * 3 + 1, 0))
            xTime_T   = CStr(xTempTbl(xIdx * 3 + 2, 0))
            If xTime_F = "" Then
                Exit For
            End If
            If xTime_T = "" Then
                xTime_T = xTime_F
            End If
            ReDim Preserve rListTbl(2, xIdx)
            rListTbl(0, xIdx) = xTimeZone
            rListTbl(1, xIdx) = xTime_F
            rListTbl(2, xIdx) = xTime_T
            rListCnt = rListCnt + 1
        Next
    End Select
    Set xParameterList = Nothing
    
    afGetTimeZoneList = True
    
End Function




Sub asCreateJSON_KintaiKihon()
'************************************************************************
'*  関数名      : Sub asCreateJSON_KintaiKihon()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************

    Response.Write "{" & afWrapStr("intResultCode")         & ":" & afWrapVal(apintResultCode)
    Response.Write "," & afWrapStr("intShimeDay")           & ":" & afWrapVal(apintShimeDay)
    Response.Write "," & afWrapStr("intGatsudoFlg")         & ":" & afWrapVal(apintGatsudoFlg)
    Response.Write "," & afWrapStr("intShimeDay_PA")        & ":" & afWrapVal(apintShimeDay_PA)
    Response.Write "," & afWrapStr("intGatsudoFlg_PA")      & ":" & afWrapVal(apintGatsudoFlg_PA)
    Response.Write "," & afWrapStr("blnSingleSetting")      & ":" & afWrapVal(apblnSingleSetting)
    Response.Write "," & afWrapStr("intWorkMarumeMinute")   & ":" & afWrapVal(apintWorkMarumeMinute)
    Response.Write "," & afWrapStr("intLeaveMarumeMinute")  & ":" & afWrapVal(apintLeaveMarumeMinute)
    Response.Write "," & afWrapStr("intRestMarumeMinute")   & ":" & afWrapVal(apintRestMarumeMinute)
    Response.Write "," & afWrapStr("strShiftBeginTime")     & ":" & afWrapStr(apstrShiftBeginTime)
    Response.Write "," & afWrapStr("intTimeDisp")           & ":" & afWrapStr(apintTimeDisp)
    Response.Write "," & afWrapStr("intFlagManageBusho")    & ":" & afWrapStr(apintFlagManageBusho)
    Response.Write "," & afWrapStr("WORK_KUBUN_CNT")        & ":" & afWrapVal(apintWorkKubunCnt) & vbCrLf
    Response.Write "," & afWrapStr("workKubun")             & ":"
    Call asCreateWorkKubunJSON_KintaiKihon()
    Response.Write "}"
End Sub

Sub asCreateWorkKubunJSON_KintaiKihon()
'************************************************************************
'*  関数名      : Sub asCreateWorkKubunJSON_KintaiKihon()
'*  機能概要    : 勤怠基本勤務区分設定リストJSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
Dim xIdx
    
    Response.Write "["
    If apintWorkKubunCnt > 0 Then
        For xIdx = 0 To apintWorkKubunCnt - 1
            If xIdx > 0 Then
                Response.Write ","
            End If
            Response.Write "{" & afWrapStr("workKubun")     & ":" & afWrapVal(aparrWorkKubunTbl(0, xIdx))
            Response.Write "," & afWrapStr("workKubunName") & ":" & afWrapStr(aparrWorkKubunTbl(1, xIdx))
            Response.Write "," & afWrapStr("workKubunType") & ":" & afWrapVal(aparrWorkKubunTbl(2, xIdx))
            Response.Write "}" & vbCrLf
        Next
    End If
    Response.Write "]"
End Sub


Function afWrapStr(ByVal vStr)
    afWrapStr = """" & vStr & """"
End Function
Function afWrapVal(ByVal vStr)
    afWrapVal = vStr
End Function

Function afGetAndWrapVisibilityJugyoinColumn(ByVal vJugyoinColumn)
'************************************************************************
'*  関数名      : Function afGetAndWrapVisibilityJugyoinColumn
'*  機能概要    : 従業員表示項目を判定してJSON用の値文字列として返却する
'*  引数        : ByVal vJugyoinColumn  : M_ｼﾌﾄ入力項目設定.項目CD(IN)
'*  戻り値      : 該当項目を表示する場合"true"、表示しない場合"false"
'*  備考        :
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    Dim xResult
    Dim xIdx
    xResult = "false"
    For xIdx = 0 To aparrJugyoinColumnCnt - 1
        If CLng(aparrJugyoinColumnTbl(0, xIdx)) = vJugyoinColumn Then
            xResult = "true"
            Exit For
        End If
    Next
    afGetAndWrapVisibilityJugyoinColumn = xResult
End Function
%>
