<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef210/const.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_jinkenhi_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_html.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_vbs.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : ★★★重要★★★
'*              : この画面のこのaspはプロトタイプの例と異なり、
'*              : データをHTMLのidJsonArea_MeisaiSearch内のJSONで返却する
'*              : 明細画面のパターンセレクトなどはmeisai_jsでHTML構築する
'*              : ※明細テーブルはレンダリング時間圧縮のためサーバ側でHTMLを作る
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
    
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
    'hidden引継
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    apintFcMode             = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apstrKitenDay           = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintShimeDay           = apRequestDataMap.GetInt("intShimeDay", 99)
    apintGatsudoFlg         = apRequestDataMap.GetInt("intGatsudoFlg", 0)
    apintShimeDay_PA        = apRequestDataMap.GetInt("intShimeDay_PA", 99)
    apintGatsudoFlg_PA      = apRequestDataMap.GetInt("intGatsudoFlg_PA", 0)

    apintTimeDisp           = apRequestDataMap.GetInt("intTimeDisp", P_CON_TIMEDISP_10)
    apintFlagManageBusho    = apRequestDataMap.GetInt("intFlagManageBusho", P_CON_BUSHO_MANAGE_FLAG_KIGYO)

    apstrLastUpdateDate     = apRequestDataMap.GetStr("strLastUpdateDate")
    '日付関連変数初期化
    apdateTodayDate = cfFormatDateYMD(Now)
    Call csGetGetudo(apdateTodayDate, apintShimeDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintShimeDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    Call csGetGetudo(cfFormatDateYMD(DateAdd("m", 1, Now)), apintShimeDay, apintGatsudoFlg, apstrNextGatsudo)
    Call csGetGetudoDate(apstrNextGatsudo, apintShimeDay, apintGatsudoFlg, apdateBeginDateNextGatsudo, apstrEndDay)
    apdateGatsudo_Toushu = apstrKitenDay
    Do While Weekday(apdateGatsudo_Toushu) <> Weekday(apdateBeginDateNextGatsudo)
        apdateGatsudo_Toushu = DateAdd("d", 1, apdateGatsudo_Toushu)
    Loop
    apdateGatsudo_Zenshu = cfFormatDateYMD(DateAdd("ww", -1, apdateGatsudo_Toushu))
    apdateTargetGatsudo     = apstrGatsudo                      'システム日の当月度'
    apdateTargetDate        = apdateTodayDate                   'システム日'
    apintTargetDays         = cfGetDaysInMonth(apdateTodayDate) 'システム日の月末日付'
    apdateCopyBaseGatsudo   = apstrGatsudo                      'システム日の当月度'
    apdateCopyBaseDate      = apdateGatsudo_Zenshu              '月度開始日前週日
    apdateCopyToGatsudo     = apstrNextGatsudo                  '翌月度'
    apdateCopyToDate        = apdateBeginDateNextGatsudo        '翌月度開始日'
    '検索条件
    apintExecKubun          = apRequestDataMap.GetInt("intExecKubun", P_CON_EXEC_KUBUN_NORMAL)
    apintTargetKikanKubun   = apRequestDataMap.GetInt("intTargetKikanKubun", P_CON_KIKAN_KUBUN_RANGE)
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY Then
        If apintTargetKikanKubun = P_CON_KIKAN_KUBUN_GATSUDO Then
            '月度指定・複写作成
            apdateCopyBaseGatsudo   = apRequestDataMap.GetStr("dateCopyFromGatsudo")
            apdateCopyBaseDate      = apRequestDataMap.GetStr("strCopyFromDateKubun")
            apdateCopyToGatsudo     = apRequestDataMap.GetStr("dateCopyToGatsudo")
        Else
            '期間指定・複写作成
            apdateCopyBaseDate      = apRequestDataMap.GetStr("dateCopyFromDate")
            apdateCopyToDate        = apRequestDataMap.GetStr("dateCopyToDate")
        End If
    Else
        If apintTargetKikanKubun = P_CON_KIKAN_KUBUN_GATSUDO Then
            '月度指定・通常作成
            apdateTargetGatsudo     = apRequestDataMap.GetStr("dateCopyFromGatsudo")
        Else
            '期間指定・通常作成
            apdateTargetDate        = apRequestDataMap.GetStr("dateCopyFromDate")
        End If
    End If
    Select Case apintTargetKikanKubun
    Case P_CON_KIKAN_KUBUN_RANGE_7DAY
        apintTargetDays     = 7
    Case P_CON_KIKAN_KUBUN_RANGE_14DAY
        apintTargetDays     = 14
    Case P_CON_KIKAN_KUBUN_RANGE
        apintTargetDays     = cfTryCLng(apRequestDataMap.GetStr("strCopyFromDays"), 31)
    End Select
    aplngKigyo              = apRequestDataMap.GetLng("lngKigyo", aplngLogonKigyoCd)
    apintTenpo              = apRequestDataMap.GetInt("intTenpo", 0)
    apintBusho              = apRequestDataMap.GetInt("intBusho", 0)
    apintJugyoinKubun       = apRequestDataMap.GetInt("intJugyoinKubun", P_CON_JUGYOIN_KUBUN_ALL)
    apstrJugyoinCd          = apRequestDataMap.GetStr("strJugyoinCd")
    apintAgeKubun           = apRequestDataMap.GetInt("intAgeKubun", P_CON_AGE_KUBUN_ALL)
    apintKanrikubun1        = apRequestDataMap.GetInt("intKanrikubun1", 0)
    apintKanrikubun2        = apRequestDataMap.GetInt("intKanrikubun2", 0)
    apintKanrikubun3        = apRequestDataMap.GetInt("intKanrikubun3", 0)
    apintInputMethod        = apRequestDataMap.GetInt("intInputMethod", P_CON_INPUT_METHOD_SHIFT_PATTERN)
    apintInputDirection     = apRequestDataMap.GetInt("intInputDirection", P_CON_INPUT_DIRECTION_VERTICAL)
    If apintInputMethod = P_CON_INPUT_METHOD_SHIFT_PATTERN Then
        apintInputRestTime  = P_CON_INPUT_REST_TIME_NONE
    Else
        apintInputRestTime  = apRequestDataMap.GetInt("intInputRestTime", P_CON_INPUT_REST_TIME_NONE)
    End If
    apblnShowTotalInfo      = apRequestDataMap.GetBool("blnShowTotalInfo")
    apblnShowDailySum       = apRequestDataMap.GetBool("blnShowDailySum")
    apblnShowSumNumber      = apRequestDataMap.GetBool("blnShowSumNumber")
    apblnShowRequiredNumber = apRequestDataMap.GetBool("blnShowRequiredNumber")
    apblnShowSumHour        = apRequestDataMap.GetBool("blnShowSumHour")
    apblnCalculateTiming    = apRequestDataMap.GetBool("blnCalculateTiming")
    apintDispTypeCopyTo     = apRequestDataMap.GetInt("intDispTypeCopyTo", P_CON_DISP_TYPE_COPYTO_MOTO)
    apintSortOrder          = apRequestDataMap.GetInt("intSortOrder", P_CON_SORT_ORDER_PATTERN)
    '勤怠基本情報
    apstrShiftBeginTime     = apRequestDataMap.GetStrNullToDefault("strShiftBeginTime", "00:00")
    

    '変数初期化処理
    apstrWorkCreateDate     = cfSetDatetime()
    apintResultCode = G_CON_RESULT_CODE_NG
    
    'データ取得時アクセスログの出力
    Call csWriteAccessLog("期間シフト入力")

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理（meisai_search_vbs.asp参照）
    '--------------------------------------------------
    If apblnIsTenpo Then
        apintTenpo = afGetLoginTenpoIdx()
    End If
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    '★画面遷移時戻ってくるためにPageMoveUtilにデータを設定する
    Set apPageMoveUtil = New PageMoveUtil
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
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call asCreateResultHTML_MeisaiSearch()
    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
%>
