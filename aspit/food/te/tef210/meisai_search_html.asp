<!-- meisai_search_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_search_html.asp
'*  機能概要    : 検索処理等で使用するHTML・JSON出力のaspファイル
'*  備考        : meisai_html.asp、meisai_ajax_search.asp
'*              : で使用される
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14 by 吉村
'*              : Rev 22.7.7   V2A9-301 ios15-ipados15対応 by 中間
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************


Sub asCreateResultHTML_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateResultHTML_MeisaiSearch()
'*  機能概要    : 結果HTML返却処理
'*  引数        : 無し
'*  備考        : レンダリング時間圧縮のためサーバ側でHTMLを作るが、
'*              : データはJSONを正とする
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14 by 吉村
'************************************************************************
%>
<textarea id="idJsonArea_MeisaiSearch" class="nodisp">
<%  Call asCreateJSON_MeisaiSearch() %>
</textarea>
<%
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Select Case apintExecKubun
        Case P_CON_EXEC_KUBUN_REFER
%>
<span style="color:red; display:inline-block; margin-bottom: 10px;">既にシフトデータが存在する日付については、申請／予定データはセットされません。</span>
<%
        Case P_CON_EXEC_KUBUN_COPY
%>
<span style="color:red; display:inline-block; margin-bottom: 10px; white-space:nowrap;">※複写先期間内に指定店舗(部署)に在籍していない従業員は、表示対象外となります。(退職された方、所属移動された方。複写元合計シフト人数にも退職者等は含みません。）</span>
<%
        End Select
%>
<table class="left" cellpadding="0" style="margin: 0px 10px 10px 0px;">
<%
        If apblnShowTotalInfo Then '総計情報表示
%>
<tr>
    <td class="clearfix" style="vertical-align:bottom;padding-bottom: 10px;" colspan="2">
        <table id="tblTotalInfo" class="left">
        <tr>
            <td class="cell_header cell_center" style="width:110px;">
                総労働時間（ｈ）
            </td>
            <td class="cell_field cell_TotalInfo" id="idTotalWorkTime">
            <%
            If (apintTimeDisp = P_CON_TIMEDISP_10) Then
            '10進表示%> 
                <% cwStr(apstrTotalWorkTime) %>
            <%
            Else
            '60進表示%>
                <%=cfConvertDecimalToSexagesimal(apstrTotalWorkTime)%>
            <%
            End If
            %>
            </td>
            <td class="cell_header cell_center" style="width:80px;">
                シフト人件費
            </td>
            <td class="cell_field cell_TotalInfo" id="idTotalShiftJinkenHi">
                <% cwStr(apstrTotalShiftJinkenHi) %>
            </td>
            <td class="cell_header cell_center" style="width:135px;">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TEF210_RateOfShiftJinkenHi')">
                    シフト人件費率（％）
                </span>
            </td>
            <td class="cell_field cell_TotalInfo" id="idRateOfShiftJinkenHi">
                <% cwStr(apstrRateOfShiftJinkenHi) %>
            </td>
        </tr>
        </table>
    </td>
</tr>
<%
        End If
%>
<tr>
    <td class="clearfix" style="vertical-align:bottom;" colspan="2">
        <table id="tblMeisaiMinimizeHeader" class="left">
        <tr>
            <td class="cell_bar cell_left" style="height:20px">
                <img src="<% = G_CON_IMG_BTN_MINIMIZE_TB %>" id="imgMinimizePattern" name="imgMinimizePattern" class="img_button"
                 alt="パターンを隠す" title="パターンを隠す" />
            </td>
        </tr>
        </table>
    </td>
</tr>
<tr>
    <td id="cellMeisaiSPTable_TopLeft" style="vertical-align:bottom;">
        <!-- 左上 -->
        <div style="display:flex;flex-direction:column;align-items:flex-end">
            <table class="tblPatternTable">
            <tbody id="tbodyPatternHeader">
            <%
            Call asCreateHTML_MeisaiSearch_PattenHeader()
            %>
            </tbody>
            </table>
            <table class="tblMeisaiLeft">
            <tbody>
            <%
            Call asCreateHTML_MeisaiSearch_JugyoinHeader()
            %>
            </tbody>
            </table>
        </div>
    </td>
    <td id="cellMeisaiSPTable_TopRight" style="vertical-align:bottom;">
        <!-- 右上 -->
        <div id="divLinkageScrollHorizontal">
            <table id="tblMeisaiSPTable_TopRight" class="tblPatternData tblPatternTable">
            <tbody id="tbodyPatternData">
            <%
            Call asCreateHTML_MeisaiSearch_PattenData()
            %>
            </tbody>
            </table>
            <table id="tblMeisaiSPTable_TopRight_Day" class="tblPatternData">
            <tbody id="tbodyDayHeader">
            <%
            Call asCreateHTML_MeisaiSearch_MonthHeader()
            Call asCreateHTML_MeisaiSearch_DayHeader()
            %>
            </tbody>
            </table>
        </div>
    </td>
</tr>
<tr>
    <td id="cellMeisaiSPTable_BottomLeft right" style="vertical-align:top;">
        <!-- 左下 -->
        <div id="divLinkageScrollVertical">
            <table class="tblMeisaiLeft right" id="tblMeisaiSPTable_BottomLeft">
            <tbody id="tbodyShiftPattenHeader">
            <%
            Call asCreateHTML_MeisaiSearch_ShiftPattenHeader()
            %>
            </tbody>
            </table>
        </div>
    </td>
    <td id="cellMeisaiSPTable_BottomRight" style="vertical-align:top;">
        <!-- 右下 -->
        <div id="divScroll" onscroll="asScrollTables();">
            <table id="tblMeisaiSPTable_BottomRight" class="tblPatternData">
            <tbody id="tbodyShiftPattenData">
            <%
            Call asCreateHTML_MeisaiSearch_ShiftPattenData()
            If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
                Call asCreateHTML_MeisaiSearch_MonthHeader()
                Call asCreateHTML_MeisaiSearch_DayHeader()
            End If
            %>
            </tbody>
            </table>
        </table>
    </td>
</tr>
</table>
<%
    End If
End Sub

Sub asCreateJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiSearch()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
    Response.Write "{" & afWrapStr("intResultCode")       & ":" & afWrapVal(apintResultCode)
    Response.Write "," & afWrapStr("strWorkCreateDate")   & ":" & afWrapStr(apstrWorkCreateDate)
    Response.Write "," & afWrapStr("strLastUpdateDate")   & ":" & afWrapStr(apstrLastUpdateDate)
    Response.Write "," & afWrapStr("intExecKubun")        & ":" & afWrapVal(apintExecKubun)
    Response.Write "," & afWrapStr("dateTargetKikanFrom") & ":" & afWrapStr(apdateTargetKikanFrom)
    Response.Write "," & afWrapStr("dateTargetKikanTo")   & ":" & afWrapStr(apdateTargetKikanTo)
    Response.Write "," & afWrapStr("lngKigyo")            & ":" & afWrapVal(aplngKigyo)
    Response.Write "," & afWrapStr("intTenpo")            & ":" & afWrapVal(apintTenpo)
    Response.Write "," & afWrapStr("intTenpoCd")          & ":" & afWrapVal(apintTenpoCd)
    Response.Write "," & afWrapStr("intBusho")            & ":" & afWrapVal(apintBusho)
    Response.Write "," & afWrapStr("intJugyoinKubun")     & ":" & afWrapVal(apintJugyoinKubun)
    Response.Write "," & afWrapStr("strJugyoinCd")        & ":" & afWrapStr(apstrJugyoinCd)
    Response.Write "," & afWrapStr("intAgeKubun")         & ":" & afWrapVal(apintAgeKubun)
    Response.Write "," & afWrapStr("intKanrikubun1")      & ":" & afWrapVal(apintKanrikubun1)
    Response.Write "," & afWrapStr("intKanrikubun2")      & ":" & afWrapVal(apintKanrikubun2)
    Response.Write "," & afWrapStr("intKanrikubun3")      & ":" & afWrapVal(apintKanrikubun3)
    Response.Write "," & afWrapStr("intSortOrder")        & ":" & afWrapVal(apintSortOrder)
    Response.Write "," & afWrapStr("intInputMethod")        & ":" & afWrapVal(apintInputMethod)
    Response.Write "," & afWrapStr("intInputDirection")     & ":" & afWrapVal(apintInputDirection)
    Response.Write "," & afWrapStr("intInputRestTime")      & ":" & afWrapVal(apintInputRestTime)
    Response.Write "," & afWrapStr("blnShowTotalInfo")      & ":" & afWrapVal(cfIIf(apblnShowTotalInfo, "true", "false"))
    Response.Write "," & afWrapStr("blnShowDailySum")       & ":" & afWrapVal(cfIIf(apblnShowDailySum, "true", "false"))
    Response.Write "," & afWrapStr("blnShowSumNumber")      & ":" & afWrapVal(cfIIf(apblnShowSumNumber, "true", "false"))
    Response.Write "," & afWrapStr("blnShowRequiredNumber") & ":" & afWrapVal(cfIIf(apblnShowRequiredNumber, "true", "false"))
    Response.Write "," & afWrapStr("blnShowSumHour")        & ":" & afWrapVal(cfIIf(apblnShowSumHour, "true", "false"))
    Response.Write "," & afWrapStr("blnCalculateTiming")    & ":" & afWrapVal(cfIIf(apblnCalculateTiming, "true", "false"))
    Response.Write "," & afWrapStr("visibleJugyoinKubun")   & ":" & afGetAndWrapVisibilityJugyoinColumn(P_CON_JUGYOIN_COL_JUGYOIN_KUBUN)
    Response.Write "," & afWrapStr("visibleJugyoinCode")    & ":" & afGetAndWrapVisibilityJugyoinColumn(P_CON_JUGYOIN_COL_JUGYOIN_CODE)
    Response.Write "," & afWrapStr("visibleNenshosha")      & ":" & afGetAndWrapVisibilityJugyoinColumn(P_CON_JUGYOIN_COL_NENSHOSHA)
    Response.Write "," & afWrapStr("visibleKanriKubun")     & ":" & afGetAndWrapVisibilityJugyoinColumn(P_CON_JUGYOIN_COL_KANRI_KUBUN)
    Response.Write "," & afWrapStr("visibleShiftRank")      & ":" & afGetAndWrapVisibilityJugyoinColumn(P_CON_JUGYOIN_COL_SHIFT_RANK)
    Response.Write "," & afWrapStr("visibleHyouka")         & ":" & afGetAndWrapVisibilityJugyoinColumn(P_CON_JUGYOIN_COL_HYOUKA)
    Response.Write "," & afWrapStr("MAX_CELL_HEIGHT")       & ":" & afWrapVal(apintMaxCellHeight)
    Response.Write "," & afWrapStr("TOTAL_CELL_HEIGHT")     & ":" & afWrapVal(apintTotalCellHeight)
    Response.Write "," & afWrapStr("PATTERN_COUNT")       & ":" & afWrapVal(apintPatternCnt)
    Response.Write "," & afWrapStr("TIME_ZONE_COUNT")     & ":" & afWrapVal(apintTimeZoneCnt)
    Response.Write "," & afWrapStr("JUGYOIN_COUNT")       & ":" & afWrapVal(apintJugyoinCnt)
    Response.Write "," & afWrapStr("DAY_COUNT")           & ":" & afWrapVal(apintTargetDays)
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        'パターン情報リスト
        Response.Write "," & afWrapStr("patternInfoList") & ":"
        Call asCreatePatternInfoListJSON_MeisaiSearch()
        '時間帯情報リスト
        Response.Write "," & afWrapStr("timeZoneList") & ":"
        Call asCreateTimeZoneInfoListJSON_MeisaiSearch()
        '年月日データリスト
        Response.Write "," & afWrapStr("dateDataList") & ":"
        Call asCreateDateDataListJSON_MeisaiSearch()
        '従業員データリスト
        Response.Write "," & afWrapStr("jugyoinDataList") & ":"
        Call asCreateJugyoinDataListJSON_MeisaiSearch()
    End If
    'シフト申請一覧用
    Response.Write "," & afWrapStr("intKikanKubun")     & ":" & afWrapVal(apintTargetKikanKubun)
    Response.Write "," & afWrapStr("dateTargetGatsudo") & ":" & afWrapStr(apdateTargetGatsudo)
    Response.Write "," & afWrapStr("intFcMode")         & ":" & afWrapVal(apintFcMode)
    Response.Write "," & afWrapStr("strKitenDay")       & ":" & afWrapStr(apstrKitenDay)
    '画面遷移用
    Response.Write "," & afWrapStr("hidBackInfo")       & ":" & afWrapStr(apPageMoveUtil.GetStringPageInfo())
    Response.Write "}"
End Sub



'******
'*----- JSON返却処理サブルーチン
'******

Sub asCreatePatternInfoListJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreatePatternInfoListJSON_MeisaiSearch()
'*  機能概要    : パターン情報リストJSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xIdx
    
    Response.Write "["
    For xIdx = 0 To apintPatternCnt - 1
        If xIdx > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("patternCd")   & ":" & afWrapVal(aparrPatternTbl(0, xIdx))
        Response.Write "," & afWrapStr("patternName") & ":" & afWrapStr(aparrPatternTbl(1, xIdx))
        Response.Write "," & afWrapStr("patternAbbr") & ":" & afWrapStr(aparrPatternTbl(2, xIdx))
        Response.Write "," & afWrapStr("workTime_F")  & ":" & afWrapStr(aparrPatternTbl(3, xIdx))
        Response.Write "," & afWrapStr("workTime_T")  & ":" & afWrapStr(aparrPatternTbl(4, xIdx))
        Response.Write "," & afWrapStr("restTime1_F") & ":" & afWrapStr(aparrPatternTbl(5, xIdx))
        Response.Write "," & afWrapStr("restTime1_T") & ":" & afWrapStr(aparrPatternTbl(6, xIdx))
        Response.Write "," & afWrapStr("restTime2_F") & ":" & afWrapStr(aparrPatternTbl(7, xIdx))
        Response.Write "," & afWrapStr("restTime2_T") & ":" & afWrapStr(aparrPatternTbl(8, xIdx))
        Response.Write "," & afWrapStr("restTime3_F") & ":" & afWrapStr(aparrPatternTbl(9, xIdx))
        Response.Write "," & afWrapStr("restTime3_T") & ":" & afWrapStr(aparrPatternTbl(10, xIdx))
        Response.Write "," & afWrapStr("isSuppress")  & ":" & afWrapVal(aparrPatternTbl(11, xIdx))
        Response.Write "}"
    Next
    Response.Write "]"
End Sub

Sub asCreateTimeZoneInfoListJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateTimeZoneInfoListJSON_MeisaiSearch()
'*  機能概要    : 時間帯情報リストJSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xIdx
    
    Response.Write "["
    For xIdx = 0 To apintTimeZoneCnt - 1
        If xIdx > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("timeZoneAbbr") & ":" & afWrapStr(aparrTimeZoneTbl(0, xIdx))
        Response.Write "," & afWrapStr("timeZone_F")   & ":" & afWrapStr(aparrTimeZoneTbl(1, xIdx))
        Response.Write "," & afWrapStr("timeZone_T")   & ":" & afWrapStr(aparrTimeZoneTbl(2, xIdx))
        Response.Write "}"
    Next
    Response.Write "]"
End Sub

Sub asCreateDateDataListJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateDateDataListJSON_MeisaiSearch()
'*  機能概要    : 年月日データリストJSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xCol
    
    Response.Write "["
    For xCol = 0 To apintDateCnt - 1
        If xCol > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("date")    & ":" & afWrapStr(aparrDateTbl(0, xCol))
        Response.Write "," & afWrapStr("weekday") & ":" & afWrapVal(aparrDateTbl(1, xCol))
        Response.Write "}"
    Next
    Response.Write "]"
End Sub

Sub asCreateJugyoinDataListJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateJugyoinDataListJSON_MeisaiSearch()
'*  機能概要    : 従業員データリストJSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    Dim xRow
    
    Response.Write "["
    For xRow = 0 To apintJugyoinCnt - 1
        If xRow > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("shainCd")          & ":" & afWrapVal(aparrJugyoinTbl(P_CON_JUGYOIN_CODE, xRow))
        Response.Write "," & afWrapStr("shainName")        & ":" & afWrapStr(aparrJugyoinTbl(P_CON_JUGYOIN_NAME, xRow))
        Response.Write "," & afWrapStr("jugyoinKubunAbbr") & ":" & afWrapStr(aparrJugyoinTbl(P_CON_JUGYOIN_KUBUN_NAME, xRow))
        Response.Write "," & afWrapStr("workTime")         & ":" & afWrapVal(aparrJugyoinTbl(P_CON_JUGYOIN_WORK_TIME, xRow))
        Response.Write "," & afWrapStr("tdClass")          & ":" & afWrapStr(cfIIf(CLng(aparrJugyoinTbl(P_CON_JUGYOIN_OUEN_FLAG, xRow)) = 1, P_CON_SETTING_CLASS_INPUT, P_CON_SETTING_CLASS_OUEN))
        '従業員マスタ労働時間設定データリスト
        Response.Write "," & afWrapStr("workSetting") & ":"
        Call asCreateWorkSettingDataListJSON_MeisaiSearch(xRow)
        '従業員シフトパターンデータリスト
        Response.Write "," & afWrapStr("shiftData") & ":"
        Call asCreateJugyoinShiftDataListJSON_MeisaiSearch(xRow)
        Response.Write "}"
    Next
    Response.Write "]"
End Sub

Sub asCreateWorkSettingDataListJSON_MeisaiSearch(ByVal vRow)
'************************************************************************
'*  関数名      : Sub asCreateWorkSettingDataListJSON_MeisaiSearch()
'*  機能概要    : 従業員マスタ労働時間設定データリストJSON返却処理
'*  引数        : ByVal vRow : 行INDEX（従業員と対応）
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xDiff
    Dim xIdx
    
    Response.Write "["
    For xIdx = 0 To 7
        If xIdx > 0 Then
            Response.Write ","
        End If
        xDiff = (xIdx * 10) + P_CON_JUGYOIN_OFFSET
        Response.Write "{" & afWrapStr("workOrRest")  & ":" & afWrapVal(aparrJugyoinTbl(xDiff + 0, vRow))
        Response.Write "," & afWrapStr("patternCd")   & ":" & afWrapVal(aparrJugyoinTbl(xDiff + 1, vRow))
        Response.Write "," & afWrapStr("workTime_F")  & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 2, vRow))
        Response.Write "," & afWrapStr("workTime_T")  & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 3, vRow))
        Response.Write "," & afWrapStr("restTime1_F") & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 4, vRow))
        Response.Write "," & afWrapStr("restTime1_T") & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 5, vRow))
        Response.Write "," & afWrapStr("restTime2_F") & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 6, vRow))
        Response.Write "," & afWrapStr("restTime2_T") & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 7, vRow))
        Response.Write "," & afWrapStr("restTime3_F") & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 8, vRow))
        Response.Write "," & afWrapStr("restTime3_T") & ":" & afWrapStr(aparrJugyoinTbl(xDiff + 9, vRow))
        Response.Write "}"
    Next
    Response.Write "]"
End Sub

Sub asCreateJugyoinShiftDataListJSON_MeisaiSearch(ByVal vRow)
'************************************************************************
'*  関数名      : Sub asCreateJugyoinShiftDataListJSON_MeisaiSearch()
'*  機能概要    : 従業員シフトパターンデータリストJSON返却処理
'*  引数        : ByVal vRow : 行INDEX（従業員と対応）
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    Dim xCol
    
    Response.Write "["
    For xCol = 0 To apintTargetDays - 1
        If xCol > 0 Then
            Response.Write ","
        End If
        Response.Write "{" & afWrapStr("workKubun")   & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_WORK_KUBUN, xCol, vRow))
        Response.Write "," & afWrapStr("patternCd")   & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_PATTERN_CD, xCol, vRow))
        Response.Write "," & afWrapStr("workTime_F")  & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, xCol, vRow))
        Response.Write "," & afWrapStr("workTime_T")  & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, xCol, vRow))
        Response.Write "," & afWrapStr("restTime1_F") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_F, xCol, vRow))
        Response.Write "," & afWrapStr("restTime1_T") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_T, xCol, vRow))
        Response.Write "," & afWrapStr("restTime2_F") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_F, xCol, vRow))
        Response.Write "," & afWrapStr("restTime2_T") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_T, xCol, vRow))
        Response.Write "," & afWrapStr("restTime3_F") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_F, xCol, vRow))
        Response.Write "," & afWrapStr("restTime3_T") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_T, xCol, vRow))
        Response.Write "," & afWrapStr("applyKubun")   & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_APPLY_KUBUN, xCol, vRow))
        Response.Write "," & afWrapStr("applySymbol")  & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_APPLY_SYMBOL, xCol, vRow))
        Response.Write "," & afWrapStr("settingKubun") & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, vRow))
        Response.Write "," & afWrapStr("settingClass") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_SETTING_CLASS, xCol, vRow))
        Response.Write "," & afWrapStr("isOuen")       & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_OUEN_FLAG, xCol, vRow))
        Response.Write "," & afWrapStr("workKubunName")& ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_WORK_KUBUN_NAME, xCol, vRow))
        '初期表示情報
        Response.Write "," & afWrapStr("registed") & ":"
        Response.Write "{" & afWrapStr("workKubun")   & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_WORK_KUBUN, xCol, vRow))
        Response.Write "," & afWrapStr("patternCd")   & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_PATTERN_CD, xCol, vRow))
        Response.Write "," & afWrapStr("workTime_F")  & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_WORKTIME_F, xCol, vRow))
        Response.Write "," & afWrapStr("workTime_T")  & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_WORKTIME_T, xCol, vRow))
        Response.Write "," & afWrapStr("restTime1_F") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME1_F, xCol, vRow))
        Response.Write "," & afWrapStr("restTime1_T") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME1_T, xCol, vRow))
        Response.Write "," & afWrapStr("restTime2_F") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME2_F, xCol, vRow))
        Response.Write "," & afWrapStr("restTime2_T") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME2_T, xCol, vRow))
        Response.Write "," & afWrapStr("restTime3_F") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME3_F, xCol, vRow))
        Response.Write "," & afWrapStr("restTime3_T") & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_REGISTED_RESTTIME3_T, xCol, vRow))
        Response.Write "}"
        '応援シフトデータリスト
        Response.Write "," & afWrapStr("ouenData") & ":"
        Call asCreateOuenDataListJSON_MeisaiSearch(xCol, vRow)
        'シフト申請情報
        Response.Write "," & afWrapStr("apply") & ":"
        Response.Write "{" & afWrapStr("count")       & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_APPLY_COUNT, xCol, vRow))
        Response.Write "," & afWrapStr("workKubun")   & ":" & afWrapVal(aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKKUBUN, xCol, vRow))
        Response.Write "," & afWrapStr("workTime_F")  & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKTIME_F, xCol, vRow))
        Response.Write "," & afWrapStr("workTime_T")  & ":" & afWrapStr(aparrJugyoinDayTbl(P_CON_IDX_APPLY_WORKTIME_T, xCol, vRow))
        Response.Write "," & afWrapStr("delegateFlg") & ":" & afWrapVal(cfIIf(CLng(aparrJugyoinDayTbl(P_CON_IDX_APPLY_DELEGATEFLG, xCol, vRow)) = 1, "true", "false"))
        Response.Write "}"
        Response.Write "}"
    Next
    Response.Write "]"
End Sub

Sub asCreateOuenDataListJSON_MeisaiSearch(ByVal vCol, ByVal vRow)
'************************************************************************
'*  関数名      : Sub asCreateOuenDataListJSON_MeisaiSearch()
'*  機能概要    : 応援シフトデータリストJSON返却処理
'*  引数        : ByVal vCol : 列INDEX（日付と対応）
'*              : ByVal vRow : 行INDEX（従業員と対応）
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xKeyOuen
    Dim xOuenTbl
    Dim xOuenIdx
    
    Response.Write "["
    xKeyOuen = CStr(aparrJugyoinTbl(P_CON_JUGYOIN_CODE, vRow)) & "_" & aparrDateTbl(0, vCol)
    If apdicJugyoinDayOuenTbl.Exists(xKeyOuen) Then
        xOuenTbl = apdicJugyoinDayOuenTbl.Item(xKeyOuen)
        For xOuenIdx = 0 To UBound(xOuenTbl, 2)
            If xOuenIdx > 0 Then
                Response.Write ","
            End If
            Response.Write "{" & afWrapStr("tenpoCode")  & ":" & afWrapVal(xOuenTbl(P_CON_OUEN_TENPO_CODE, xOuenIdx))
            Response.Write "," & afWrapStr("bushoCode")  & ":" & afWrapVal(xOuenTbl(P_CON_OUEN_BUSHO_CODE, xOuenIdx))
            Response.Write "," & afWrapStr("tenpoName")  & ":" & afWrapStr(xOuenTbl(P_CON_OUEN_TENPO_NAME, xOuenIdx))
            Response.Write "," & afWrapStr("bushoName")  & ":" & afWrapStr(xOuenTbl(P_CON_OUEN_BUSHO_NAME, xOuenIdx))
            Response.Write "," & afWrapStr("workTime_F") & ":" & afWrapStr(xOuenTbl(P_CON_OUEN_WORK_TIME_F, xOuenIdx))
            Response.Write "," & afWrapStr("workTime_T") & ":" & afWrapStr(xOuenTbl(P_CON_OUEN_WORK_TIME_T, xOuenIdx))
            Response.Write "}"
        Next
    End If
    Response.Write "]"
End Sub



'******
'*----- HTML作成処理サブルーチン
'******

Sub asCreateHTML_MeisaiSearch_PattenHeader()
'************************************************************************
'*  関数名      : Sub asCreateHTML_MeisaiSearch_PattenHeader()
'*  機能概要    : 左上ヘッダ(パターン名称)のHTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xIdx
    Select Case apintInputMethod
    Case P_CON_INPUT_METHOD_SHIFT_PATTERN
        For xIdx = 0 To apintPatternCnt - 1
%>
<tr>
    <td class="cell_header cell_PatternHeader"><% = aparrPatternTbl(2, xIdx) %>（<% = aparrPatternTbl(3, xIdx) %>～<% = aparrPatternTbl(4, xIdx) %>）</td>
</tr>
<%
        Next
%>
<tr>
    <td class="cell_header cell_PatternHeader">パターン外</td>
</tr>
<%
    Case P_CON_INPUT_METHOD_TIME_HHMM
        For xIdx = 0 To apintTimeZoneCnt - 1
%>
<tr>
    <td class="cell_header cell_PatternHeader"><% cwStr(aparrTimeZoneTbl(0, xIdx)) %></td>
</tr>
<%
        Next
    End Select
    If apblnShowSumNumber Then '合計シフト人数表示
        If apintExecKubun = P_CON_EXEC_KUBUN_COPY Then
%>
<tr>
    <td class="cell_header cell_PatternHeader">複写元合計シフト人数</td>
</tr>
<%
        End If
%>
<tr>
    <td class="cell_header cell_PatternHeader">合計シフト人数</td>
</tr>
<%
    End If
    If apblnShowRequiredNumber Then
%>
<tr>
    <td class="cell_header cell_PatternHeader">必要合計人数</td>
</tr>
<%
    End If
    If apblnShowSumHour Then
%>
<tr>
    <td class="cell_header cell_PatternHeader">合計シフト時間（ｈ）</td>
</tr>
<%
    End If
%>
<%
End Sub

Sub asCreateHTML_MeisaiSearch_PattenData()
'************************************************************************
'*  関数名      : Sub asCreateHTML_MeisaiSearch_PattenData()
'*  機能概要    : 右上データ(パターン単位集計データ)のHTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    Dim xPatternCd
    Dim xCol
    Dim xIdx
    Select Case apintInputMethod
    Case P_CON_INPUT_METHOD_SHIFT_PATTERN
        'パターン別集計データ
        For xIdx = 0 To apintPatternCnt - 1
            xPatternCd = CLng(aparrPatternTbl(0, xIdx))
%>
<tr>
<%
            For xCol = 0 To apintTargetDays - 1
%>
    <td class="cell_field cell_center cell_PatternMeisai" id="cell_PatternMeisai<% = xIdx %>_<% = xCol %>">
        <% = afCountShiftPattern(xPatternCd, xCol) %>
    </td>
<%
            Next
%>
</tr>
<%
        Next
        xIdx = apintPatternCnt
%>
<tr>
<%
    'パターン外集計データ
    For xCol = 0 To apintTargetDays - 1
%>
    <td class="cell_field cell_center cell_PatternMeisai" id="cell_PatternMeisai<% = xIdx %>_<% = xCol %>">
        <% = afCountShiftNoPattern(xCol) %>
    </td>
<%
    Next
%>
</tr>
<%
    Case P_CON_INPUT_METHOD_TIME_HHMM
        '時間帯別集計データ
        For xIdx = 0 To apintTimeZoneCnt - 1
%>
<tr>
<%
            For xCol = 0 To apintTargetDays - 1
%>
    <td class="cell_field cell_center cell_PatternMeisai" id="cell_TimeZoneMeisai<% = xIdx %>_<% = xCol %>">
        <% = afCountTimeZone(aparrTimeZoneTbl(1, xIdx), aparrTimeZoneTbl(2, xIdx), xCol) %>
    </td>
<%
            Next
%>
</tr>
<%
        Next
    End Select
    If apblnShowSumNumber Then '合計シフト人数表示
        If apintExecKubun = P_CON_EXEC_KUBUN_COPY Then
%>
<tr>
<%
            '複写元合計シフト人数
            For xCol = 0 To apintTargetDays - 1
%>
    <td class="cell_field cell_center cell_PatternMeisai">
        <% = aparrCountShiftCopyBaseTbl(0, xCol) %>
    </td>
<%
            Next
%>
</tr>
<%
        End If
%>
<tr>
<%
        '合計シフト人数
        For xCol = 0 To apintTargetDays - 1
%>
    <td class="cell_field cell_center cell_PatternMeisai" id="cell_PatternMeisai_SumNumber_<% = xCol %>">
        <% = afCountShiftSumNumber(xCol) %>
    </td>
<%
        Next
%>
</tr>
<%
    End If
    If apblnShowRequiredNumber Then '必要合計人数表示
%>
<tr>
<%
        For xCol = 0 To apintTargetDays - 1
%>
    <td class="cell_field cell_center cell_PatternMeisai">
        <% = aparrRequiredNumberTbl(0, xCol) %>
    </td>
<%
        Next
%>
</tr>
<%
    End If
    If apblnShowSumHour Then '合計シフト時間表示
%>
<tr>
<%
        For xCol = 0 To apintTargetDays - 1
%>
    <td class="cell_field cell_center cell_PatternMeisai" id="cell_PatternMeisai_SumHour_<% = xCol %>">
        <%
        If (apintTimeDisp = P_CON_TIMEDISP_10) Then
        '10進表示%> 
            <% = afCaluculateSumHour(xCol) %>
        <%
        Else
        '60進表示%>
            <%=cfConvertDecimalToSexagesimal(afCaluculateSumHour(xCol))%>
        <%
        End If
        %>        
    </td>
<%
        Next
%>
</tr>
<%
    End If
End Sub

Function afCountShiftPattern(ByVal vPatternCd, ByVal vCol)
'************************************************************************
'*  関数名      : Function afCountShiftPattern()
'*  機能概要    : シフトパターンのカウント処理
'*  引数        : ByVal vPatternCd : シフトパターンCD
'*              : ByVal vCol       : 列INDEX(日付と対応)
'*  戻り値      : シフトパターンのカウント
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xResult
    Dim xIdx
    xResult = 0
    For xIdx = 0 To apintJugyoinCnt - 1
        If aparrJugyoinDayTbl(P_CON_IDX_PATTERN_CD, vCol, xIdx) = vPatternCd Then
            xResult = xResult + 1
        End If
    Next
    afCountShiftPattern = xResult
End Function

Function afCountShiftNoPattern(ByVal vCol)
'************************************************************************
'*  関数名      : Function afCountShiftNoPattern()
'*  機能概要    : パターン外のカウント処理
'*  引数        : ByVal vCol       : 列INDEX(日付と対応)
'*  戻り値      : パターン外のカウント
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xResult
    Dim xIdx
    xResult = 0
    For xIdx = 0 To apintJugyoinCnt - 1
        If aparrJugyoinDayTbl(P_CON_IDX_PATTERN_CD, vCol, xIdx) = 0 And _
           aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, vCol, xIdx) <> "" Then
            xResult = xResult + 1
        End If
    Next
    afCountShiftNoPattern = xResult
End Function

Function afCountTimeZone(ByVal vTimeZone_F, ByVal vTimeZone_T, ByVal vCol)
'************************************************************************
'*  関数名      : Function afCountTimeZone()
'*  機能概要    : 時間帯のカウント処理
'*  引数        : ByVal vTimeZone_F : 時間帯開始時刻
'*              : ByVal vTimeZone_T : 時間帯終了時刻
'*              : ByVal vCol        : 列INDEX(日付と対応)
'*  戻り値      : 時間帯のカウント
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
    Dim xResult
    Dim xTimeZoneMinute_F '時間帯開始(分)
    Dim xTimeZoneMinute_T '時間帯終了(分)
    Dim xWorkTimeMinute_F '労働時間開始(分)
    Dim xWorkTimeMinute_T '労働時間終了(分)
    Dim xRow
    xResult = 0
    
    Call csOutputLogDebug("afCountTimeZone(meisai_search_vbs.asp)", "vTimeZone_F=" & vTimeZone_F & ", vTimeZone_T=" & vTimeZone_T & ", vCol=" & vCol, apblnConst_DebugMode)
    xTimeZoneMinute_F = afConvertMinute(vTimeZone_F)
    xTimeZoneMinute_T = afConvertMinute(vTimeZone_T)
    
    If Not IsNull(xTimeZoneMinute_F) And Not IsNull(xTimeZoneMinute_T) Then
        For xRow = 0 To apintJugyoinCnt - 1
            xWorkTimeMinute_F = afConvertMinute(aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, vCol, xRow))
            xWorkTimeMinute_T = afConvertMinute(aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, xRow))
            If Not IsNull(xWorkTimeMinute_F) And Not IsNull(xWorkTimeMinute_T) Then
                If xTimeZoneMinute_F = xTimeZoneMinute_T Then
                    xResult = xResult + 1
                ElseIf xTimeZoneMinute_F < xTimeZoneMinute_T Then
                    '「時間帯の開始時刻＜時間帯の終了時刻」なので以下のいずれかでカウント
                    '・出勤が時間帯の期間に含まれる(時間帯の開始時刻≦出勤＜時間帯の終了時刻)
                    '・退勤が時間帯の期間に含まれる(時間帯の開始時刻＜退勤≦時間帯の終了時刻)
                    '・出勤～退勤が時間帯を含んでいるケース
                    '→(出勤≦時間帯の開始時刻＜時間帯の終了時刻≦退勤)
                    '→(00:00≦時間帯の開始時刻＜時間帯の終了時刻≦退勤＜出勤)
                    '→(退勤＜出勤≦時間帯の開始時刻＜時間帯の終了時刻≦24:00)
                    If xTimeZoneMinute_F <= xWorkTimeMinute_F And xWorkTimeMinute_F < xTimeZoneMinute_T Then
                        xResult = xResult + 1
                    ElseIf xTimeZoneMinute_F < xWorkTimeMinute_T And xWorkTimeMinute_T <= xTimeZoneMinute_T Then
                        xResult = xResult + 1
                    ElseIf xWorkTimeMinute_F <= xTimeZoneMinute_F And xTimeZoneMinute_T <= xWorkTimeMinute_T Then
                        xResult = xResult + 1
                    ElseIf xWorkTimeMinute_T < xWorkTimeMinute_F Then
                        If xTimeZoneMinute_T <= xWorkTimeMinute_T Then
                            xResult = xResult + 1
                        ElseIf xWorkTimeMinute_F <= xTimeZoneMinute_F Then
                            xResult = xResult + 1
                        End If
                    End If
                Else
                    '「時間帯の開始時刻＞時間帯の終了時刻」なので以下のいずれかでカウント
                    '・出勤が0:00～時間帯の終了時刻の期間に含まれる→(出勤 ＜ 時間帯の終了時刻)
                    '・退勤が時間帯の開始時刻～24:00の期間に含まれる→(時間帯の開始時刻 ＜ 退勤)
                    '・出勤～退勤が時間帯を含んでいるケース→(出勤 ≧ 退勤)
                    '(出勤 ≧ 退勤) Or (時間帯の開始時刻 ＜ 退勤) Or (出勤 ＜ 時間帯の終了時刻)
                    If (xWorkTimeMinute_F >= xWorkTimeMinute_T) Or (xTimeZoneMinute_F < xWorkTimeMinute_T) Or (xWorkTimeMinute_F < xTimeZoneMinute_T) Then
                        xResult = xResult + 1
                    End If
                End If
            End If
        Next
    End If
    Call csOutputLogDebug("afCountTimeZone(meisai_search_vbs.asp)", "xResult=" & xResult, apblnConst_DebugMode)
    afCountTimeZone = xResult
End Function

Function afConvertMinute(ByVal vTime)
'************************************************************************
'*  関数名      : Function afConvertMinute()
'*  機能概要    : 時刻文字列を0:00を起点０とした分に変換する
'*  引数        : ByVal vTime : HH:MM形式の時刻文字列
'*  戻り値      : 0:00を起点０とした数値（分）またはnull
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    Dim xMinute
    
On Error Resume Next
    
    afConvertMinute = Null
    If Len(vTime) = 5 And InStr(vTime, ":") > 0 Then
        afConvertMinute = CLng(Left(vTime, 2)) * 60 + CLng(Right(vTime, 2))
    End If
End Function

Function afCountShiftSumNumber(ByVal vCol)
'************************************************************************
'*  関数名      : Function afCountShiftSumNumber()
'*  機能概要    : 合計シフト人数のカウント処理
'*  引数        : ByVal vCol       : 列INDEX(日付と対応)
'*  戻り値      : 合計シフト人数のカウント
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xResult
    Dim xIdx
    xResult = 0
    For xIdx = 0 To apintJugyoinCnt - 1
        If aparrJugyoinDayTbl(P_CON_IDX_PATTERN_CD, vCol, xIdx) > 0 Or _
           aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, vCol, xIdx) <> "" Then
            xResult = xResult + 1
        End If
    Next
    afCountShiftSumNumber = xResult
End Function

Function afCaluculateSumHour(ByVal vCol)
'************************************************************************
'*  関数名      : Function afCaluculateSumHour()
'*  機能概要    : 合計シフト時間の算出処理
'*  引数        : ByVal vCol       : 列INDEX(日付と対応)
'*  戻り値      : 合計シフト時間
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xResult
    Dim xRow
    xResult = 0
    
    For xRow = 0 To apintJugyoinCnt - 1
        xResult = xResult + cfTryCCur(aparrJugyoinDayTbl(P_CON_IDX_WORK_TIME, vCol, xRow), 0)
    Next
    afCaluculateSumHour = FormatNumber(xResult, 2, -1, 0, 0)
End Function

Sub asCreateHTML_MeisaiSearch_MonthHeader()
'************************************************************************
'*  関数名      : Sub asCreateHTML_MeisaiSearch_MonthHeader()
'*  機能概要    : 右上ヘッダ(月ヘッダ)のHTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
<tr>
<%  If Month(apdateTargetKikanFrom) = Month(apdateTargetKikanTo) Then %>
    <td class="cell_header" colspan="<% = apintTargetDays %>"><% = Month(apdateTargetKikanFrom) %>月</td>
<%  Else %>
    <td class="cell_header" colspan="<% = apintTargetDays - Day(apdateTargetKikanTo) %>"><% = Month(apdateTargetKikanFrom) %>月</td>
    <td class="cell_header" colspan="<% = Day(apdateTargetKikanTo) %>"><% = Month(apdateTargetKikanTo) %>月</td>
<%  End If %>
<%  If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
    <td class="cell_header cell_center cell_RightJugyoinName" rowspan="2">氏名</td>
<%  End If %>
</tr>
<%
End Sub

Sub asCreateHTML_MeisaiSearch_DayHeader()
'************************************************************************
'*  関数名      : Sub asCreateHTML_MeisaiSearch_DayHeader()
'*  機能概要    : 右上ヘッダ(日付ヘッダ)のHTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　  : Rev 15.9.02  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    Dim xDate
    Dim xWeekClass
    Dim xCol
%>
<tr>
<%
    For xCol = 0 To apintDateCnt - 1
        xDate = CDate(aparrDateTbl(0, xCol))
        If CLng(aparrDateTbl(1, xCol)) = 0 or CLng(aparrDateTbl(1, xCol)) = 7 Then
        '日曜or祝日
            xWeekClass = "cell_header_Sun"
        Else
            If (CLng(aparrDateTbl(1, xCol)) = 6) Then
            '土曜
                xWeekClass = "cell_header_Sat"
            Else
            '平日
                xWeekClass = "cell_header"
            End If
        End If

%>
    <td class="<% = xWeekClass %> cell_center cell_Date" id="cell_Day_<% = xCol %>">
        <% If apblnEnableLinkTEF060 Then %>
        <span class="spanDescriptionLink" onclick="asMovePageTEF060(1, '<% = xDate %>', null);"><span class="day"><% = Day(xDate) %></span>(<% = WeekDayName(WeekDay(xDate), True) %>)</span>
        <% Else %>
        <span class="day"><% = Day(xDate) %></span>(<% = WeekDayName(WeekDay(xDate), True) %>)
        <% End If %>
    </td>
<%
    Next
%>
</tr>
<%
End Sub

Sub asCreateHTML_MeisaiSearch_JugyoinHeader()
'************************************************************************
'*  関数名      : Sub asCreateHTML_MeisaiSearch_JugyoinHeader()
'*  機能概要    : 左下ヘッダ(従業員ヘッダヘッダ)のHTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14 by 吉村
'************************************************************************
Dim xIdx



%>
<tr>
    <%
    For xIdx = 0 To UBound(aparrJugyoinColumnTbl, 2)
        Select Case CLng(aparrJugyoinColumnTbl(0, xIdx))
        Case P_CON_JUGYOIN_COL_JUGYOIN_KUBUN
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_JugyoinKubun">
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <div style="width:100%; height:100%; display:flex; flex-direction:column; justify-content: space-between;">
            <div style="text-align: right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_JugyoinKubun" class="img_button" alt="閉じる" title="閉じる" /></div>
            <span>従区</span>
            <span>&nbsp;</span>
        </div>
        <% ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_JugyoinKubun" class="img_button" style="margin-left:15px;" alt="閉じる" title="閉じる" />
        <br>
        従区
        <% Else %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_JugyoinKubun" class="img_button imgCloseMeisai" alt="閉じる" title="閉じる" />
        従区
        <% End If %>
    </td>
    <%
        Case P_CON_JUGYOIN_COL_JUGYOIN_CODE
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_JugyoinCode">
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <div style="width:100%; height:100%; display:flex; flex-direction:column; justify-content: space-between;">
            <div style="text-align: right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_JugyoinCode" class="img_button" alt="閉じる" title="閉じる" /></div>
            <span>従業員CD</span>
            <span>&nbsp;</span>
        </div>
        <% ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_JugyoinCode" class="img_button" style="margin-left:45px;" alt="閉じる" title="閉じる" />
        <br>
        従業員CD
        <% Else %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_JugyoinCode" class="img_button imgCloseMeisai" alt="閉じる" title="閉じる" />
        従業員CD
        <% End If %>
    </td>
    <%
        Case P_CON_JUGYOIN_COL_JUGYOIN_NAME
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_JugyoinName">
        氏名
    </td>
    <%
        Case P_CON_JUGYOIN_COL_NENSHOSHA
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_Nenshosha">
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <div style="width:100%; height:100%; display:flex; flex-direction:column; justify-content: space-between;">
            <div style="text-align: right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_Nenshosha" class="img_button" alt="閉じる" title="閉じる" /></div>
            <span>年少者</span>
            <span>&nbsp;</span>
        </div>
        <% ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_Nenshosha" class="img_button" style="margin-left:35px;" alt="閉じる" title="閉じる" />
        <br>
        年少者
        <% Else %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_Nenshosha" class="img_button imgCloseMeisai" alt="閉じる" title="閉じる" />
        年少者
        <% End If %>
    </td>
    <%
        Case P_CON_JUGYOIN_COL_KANRI_KUBUN
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_KanriKubun">
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <div style="width:100%; height:100%; display:flex; flex-direction:column; justify-content: space-between;">
            <div style="text-align: right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_KanriKubun" class="img_button" alt="閉じる" title="閉じる" /></div>
            <span>管理区分</span>
            <span>&nbsp;</span>
        </div>
        <% ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_KanriKubun" class="img_button" style="margin-left:165px;" alt="閉じる" title="閉じる" />
        <br>
        管理区分
        <% Else %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_KanriKubun" class="img_button imgCloseMeisai" alt="閉じる" title="閉じる" />
        管理区分
        <% End If %>
    </td>
    <%
        Case P_CON_JUGYOIN_COL_SHIFT_RANK
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_ShiftRank">
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <div style="width:100%; height:100%; display:flex; flex-direction:column; justify-content: space-between;">
            <div style="text-align: right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_ShiftRank" class="img_button" alt="閉じる" title="閉じる" /></div>
            <span>ﾗﾝｸ</span>
            <span>&nbsp;</span>
        </div>
        <% ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_ShiftRank" class="img_button" style="margin-left:25px;" alt="閉じる" title="閉じる" />
        <br>
        ﾗﾝｸ
        <% Else %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_ShiftRank" class="img_button imgCloseMeisai" alt="閉じる" title="閉じる" />
        ﾗﾝｸ
        <% End If %>
    </td>
    <%
        Case P_CON_JUGYOIN_COL_HYOUKA
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_Hyouka">
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <div style="width:100%; height:100%; display:flex; flex-direction:column; justify-content: space-between;">
            <div style="text-align: right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_Hyouka" class="img_button" alt="閉じる" title="閉じる" /></div>
            <span>評価</span>
            <span>&nbsp;</span>
        </div>
        <% ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_Hyouka" class="img_button" style="margin-left:60px;" alt="閉じる" title="閉じる" />
        <br>
        評価
        <% Else %>
        <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" name="imgCloseMeisai_Hyouka" class="img_button imgCloseMeisai" alt="閉じる" title="閉じる" />
        評価
        <% End If %>
    </td>
    <%
        Case P_CON_JUGYOIN_COL_WORK_TIME
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_JugyoinWorkTime">労働</td>
    <%
        End Select
    Next
    If apintInputMethod = P_CON_INPUT_METHOD_SHIFT_PATTERN Then
    %>
    <td class="cell_header cell_DataHeaderLeft cell_center cell_CheckAll">選択</td>
    <%
    End If
    %>
</tr>
<%
End Sub

Sub asCreateHTML_MeisaiSearch_ShiftPattenHeader()
'************************************************************************
'*  関数名      : Sub asCreateHTML_MeisaiSearch_ShiftPattenHeader()
'*  機能概要    : 左下ヘッダ(従業員ヘッダ)のHTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
    Dim xintOuenFlg
    Dim xTdClass
    Dim xHeight
    Dim xFlgLineBreak
    Dim xRow
    Dim xIdx
    Dim xRestIdx
    Dim xIsFirstCol
    For xRow = 0 To apintJugyoinCnt - 1
        xintOuenFlg = CLng(aparrJugyoinTbl(P_CON_JUGYOIN_OUEN_FLAG, xRow))
        xTdClass = cfIIf(xintOuenFlg = 1, P_CON_SETTING_CLASS_OUEN, P_CON_SETTING_CLASS_INPUT)
        xHeight = afGetCellHeight(xRow)
%>
<tr>
    <%
        For xIdx = 0 To UBound(aparrJugyoinColumnTbl, 2)
            Select Case CLng(aparrJugyoinColumnTbl(0, xIdx))
            Case P_CON_JUGYOIN_COL_JUGYOIN_KUBUN    '従業員区分'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_center cell_JugyoinKubun" style="height:<% = xHeight %>px;">
        <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_KUBUN_NAME, xRow)) %>
    </td>
    <%
            Case P_CON_JUGYOIN_COL_JUGYOIN_CODE     '従業員CD'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_right cell_JugyoinCodeData cell_JugyoinCode" style="height:<% = xHeight %>px;">
        <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_CODE, xRow)) %>
    </td>
    <%
            Case P_CON_JUGYOIN_COL_JUGYOIN_NAME     '氏名'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_left cell_JugyoinName" style="height:<% = xHeight %>px;">
        <% If apblnEnableLinkTEF060 Then %>
        <span class="forLinkText" onclick="asMovePageTEF060(2, null, <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_CODE, xRow)) %>);"><% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_NAME, xRow)) %></span>
        <% Else %>
        <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_NAME, xRow)) %>
        <% End If %>
    </td>
    <%
            Case P_CON_JUGYOIN_COL_NENSHOSHA        '年少者'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_center cell_Nenshosha" style="height:<% = xHeight %>px;">
        <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_NENSHOSHA, xRow)) %>
    </td>
    <%
            Case P_CON_JUGYOIN_COL_KANRI_KUBUN      '管理区分'
    %>
    <%%>
    <td class="<% = xTdClass %> cell_jugyoin cell_center cell_KanriKubun" style="height:<% = xHeight %>px;">
        <%
        xFlgLineBreak = False
        If aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_1, xRow) <> "" Then
            If xFlgLineBreak Then
                Response.Write "<br>"
            End If
            cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_1, xRow))
            xFlgLineBreak = True
        End If
        If aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_2, xRow) <> "" Then
            If xFlgLineBreak Then
                Response.Write "<br>"
            End If
            cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_2, xRow))
            xFlgLineBreak = True
        End If
        If aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_3, xRow) <> "" Then
            If xFlgLineBreak Then
                Response.Write "<br>"
            End If
            cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_KANRI_KUBUN_3, xRow))
            xFlgLineBreak = True
        End If
        %>
    </td>
    <%
            Case P_CON_JUGYOIN_COL_SHIFT_RANK       'ランク'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_center cell_ShiftRank" style="height:<% = xHeight %>px;">
        <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_SHIFT_RANK, xRow)) %>
    </td>
    <%
            Case P_CON_JUGYOIN_COL_HYOUKA           '評価'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_center cell_Hyouka" style="height:<% = xHeight %>px;">
        <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_HYOUKA, xRow)) %>
    </td>
    <%
            Case P_CON_JUGYOIN_COL_WORK_TIME        '従業員計労働時間'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_right cell_JugyoinWorkTime" id="cell_JugyoinWorkTime_<% = xRow %>" style="height:<% = xHeight %>px;">
        <%
        If (apintTimeDisp = P_CON_TIMEDISP_10) Then
        '10進表示%> 
            <% = FormatNumber(aparrJugyoinTbl(P_CON_JUGYOIN_WORK_TIME, xRow), 2, -1, 0, -1) %>
        <%
        Else
        '60進表示%>
            <%=cfConvertDecimalToSexagesimal(aparrJugyoinTbl(P_CON_JUGYOIN_WORK_TIME, xRow))%>
        <%
        End If
        %>    
    </td>
    <%
            End Select
        Next
        If apintInputMethod = P_CON_INPUT_METHOD_SHIFT_PATTERN Then '選択'
    %>
    <td class="<% = xTdClass %> cell_jugyoin cell_center cell_CheckAll" style="height:<% = xHeight %>px;">
        <% If xintOuenFlg = 0 Then %>
        <input type="checkbox" id="blnCheckAll_<% = xRow %>" rowIdx="<% = xRow %>" class="blnCheckAll" value="1"
         onclick="asChangeJugyoinCheckbox(this.checked, <% = xRow %>);">
        <% End If %>
    </td>
    <%
        End If
    %>
</tr>
<%
    Next
    
End Sub

Sub asCreateHTML_MeisaiSearch_ShiftPattenData()
'************************************************************************
'*  関数名      : Sub asCreateHTML_MeisaiSearch_ShiftPattenData()
'*  機能概要    : 右下データ(シフトパターンデータ)のHTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
    Dim xEditableMeisai
    Dim xIsChecked
    Dim xHeight
    Dim xTextStyle
    Dim xWorkTimeWidth
    Dim xRow
    Dim xCol
    Dim xLabelWorkTime
    Dim xHtml
    Dim xRestTimeF
    Dim xRestTimeT
    Dim xLabelRestTime
    Dim xRestSymbol
    Dim xRestSymbolSize
    Dim xRestSymbolClass
    Dim xRestIdx
    If cfEqDeviceType(G_CON_DEVICE_IPAD) Then
        xTextStyle = "width:45px"
        xWorkTimeWidth = 115
        xRestSymbolSize = 6
    ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
        xTextStyle = "width:46px"
        xWorkTimeWidth = 115
        xRestSymbolSize = 7
    Else
        'G_CON_DEVICE_PC
        xTextStyle = ""
        xWorkTimeWidth = 105
        xRestSymbolSize = 9
    End If
    For xRow = 0 To apintJugyoinCnt - 1
        xHeight = afGetCellHeight(xRow)
%>
<tr>
    <%
        For xCol = 0 To apintTargetDays - 1
            xEditableMeisai = (CLng(aparrJugyoinTbl(P_CON_JUGYOIN_OUEN_FLAG, xRow)) = 0)
            If aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, xRow) = P_CON_SETTING_KUBUN_OUEN Then
                xEditableMeisai = False
            End If
            If aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, xRow) = P_CON_SETTING_KUBUN_DISABLED Then
                xEditableMeisai = False
            End If
            If apintInputMethod = P_CON_INPUT_METHOD_TIME_HHMM Then
                If apintInputRestTime < P_CON_INPUT_REST_TIME_1TO1 And aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_F, xCol, xRow) <> "" Then
                    xEditableMeisai = False
                End If
                If apintInputRestTime < P_CON_INPUT_REST_TIME_1TO2 And aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_F, xCol, xRow) <> "" Then
                    xEditableMeisai = False
                End If
                If apintInputRestTime < P_CON_INPUT_REST_TIME_1TO3 And aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_F, xCol, xRow) <> "" Then
                    xEditableMeisai = False
                End If
            End If
            xIsChecked = (aparrJugyoinDayTbl(P_CON_IDX_WORK_KUBUN, xCol, xRow) <> P_CON_WORK_KUBUN_PUBLIC_HOLIDAY)
            If aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, xCol, xRow) = "" Then
                xLabelWorkTime = ""
            Else
                xLabelWorkTime = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, xCol, xRow) & " ～ " & aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, xCol, xRow)
            End If
            xHtml = afGetPatternHtml(xRow, xCol)
            If apintInputMethod = P_CON_INPUT_METHOD_TIME_HHMM And xHtml = P_CON_WORK_SYMBOL_HOLIDAY Then
                xEditableMeisai = False
            End If
    %>
    <td class="<% = aparrJugyoinDayTbl(P_CON_IDX_SETTING_CLASS, xCol, xRow) %> cell_jugyoin cell_center cell_DataRight cell_ShiftPattenData"
     id="cell_ShiftPattenData<% = xRow %>_<% = xCol %>" style="height:<% = xHeight %>px;">
        <table style="margin: 0px auto;">
        <tbody>
        <tr>
            <% If apintInputMethod = P_CON_INPUT_METHOD_TIME_HHMM Then %>
            <td style="width:<% cwStr(xWorkTimeWidth) %>px">
                <div id="idTextWorkTime_<% = xRow %>_<% = xCol %>" class="<% cwStr(cfIIf(xEditableMeisai, "", "nodisp")) %>">
                    <input type="text" id="strWorkTime_F_<% = xRow %>_<% = xCol %>" class="txtNum5 txt_center workTime timeFrom" maxlength="5" value="<% cwStr(aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, xCol, xRow)) %>"
                     onkeyup="if (window.event.keyCode==13) {asMoveInputTimeFocus(0, true, <% cwStr(xRow) %>, <% cwStr(xCol) %>);}" style="<% cwStr(xTextStyle) %>"
                     onfocus="asOnFocusInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)"
                     onblur="asOnBlurInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)">
                     ～ 
                    <input type="text" id="strWorkTime_T_<% = xRow %>_<% = xCol %>" class="txtNum5 txt_center workTime timeTo" maxlength="5" value="<% cwStr(aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, xCol, xRow)) %>"
                     onkeyup="if (window.event.keyCode==13) {asMoveInputTimeFocus(0, false, <% cwStr(xRow) %>, <% cwStr(xCol) %>);}" style="<% cwStr(xTextStyle) %>"
                     onfocus="asOnFocusInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)"
                     onblur="asOnBlurInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)">
                </div>
                <span id="lblWorkTime_<% = xRow %>_<% = xCol %>" class="<% cwStr(cfIIf(xEditableMeisai, "nodisp", "")) %>"><% cwStr(xLabelWorkTime) %></span>
            </td>
            <% Else %>
            <%  If xEditableMeisai Then %>
            <td>
                <input type="checkbox" id="blnDay<% = xRow %>_<% = xCol %>" rowIdx="<% = xRow %>" colIdx="<% = xCol %>" class="blnDay blnDay<% = xRow %>" value="1"
                 onclick="asChangeDayCheckbox(this.checked, <% = xRow %>, <% = xCol %>);" <% = cfIIf(xIsChecked, "checked", "") %>>
            </td>
            <%  End If %>
            <% End If %>
            <td>
                <% If aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, xRow) = P_CON_SETTING_KUBUN_DISABLED Then %>
                &nbsp;
                <% Else %>
                <span id="lblShiftPatten<% = xRow %>_<% = xCol %>" class="lblShiftPatten nodisp"><% = xHtml %></span>
                <span id="linkShiftPatten<% = xRow %>_<% = xCol %>" rowIdx="<% = xRow %>" colIdx="<% = xCol %>" class="linkShiftPatten"
                 onclick="asOpenPopupShiftOfDayLayer(<% = xRow %>, <% = xCol %>);"><% = xHtml %></span>
                <% End If %>
            </td>
            <td valign="top"><%'MEMO:固定幅設定するならwidth:11px'%>
                <span id="idApply<% = xRow %>_<% = xCol %>" class="smallApply"><% = aparrJugyoinDayTbl(P_CON_IDX_APPLY_SYMBOL, xCol, xRow) %></span>
            </td>
        </tr>
        <%
            For xRestIdx = 1 To apintInputRestTime
                Select Case xRestIdx
                Case 1
                    xRestTimeF = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_F, xCol, xRow)
                    xRestTimeT = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME1_T, xCol, xRow)
                    xRestSymbol = "休１"
                Case 2
                    xRestTimeF = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_F, xCol, xRow)
                    xRestTimeT = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME2_T, xCol, xRow)
                    xRestSymbol = "休２"
                Case 3
                    xRestTimeF = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_F, xCol, xRow)
                    xRestTimeT = aparrJugyoinDayTbl(P_CON_IDX_RESTTIME3_T, xCol, xRow)
                    xRestSymbol = "休３"
                End Select
                If xRestTimeF = "" Then
                    xLabelRestTime = ""
                Else
                    xLabelRestTime = xRestTimeF & " ～ " & xRestTimeT
                End If
                
                xRestSymbolClass = ""
                If xHtml = P_CON_WORK_SYMBOL_HOLIDAY Then
                    xRestSymbolClass = "nodisp"
                End If
                If aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, xRow) = P_CON_SETTING_KUBUN_OUEN Then
                    If xLabelRestTime = "" Then
                        xRestSymbolClass = "nodisp"
                    End If 
                End If
        %>
        <tr>
            <td>
                <div id="idTextRestTime<% = xRestIdx %>_<% = xRow %>_<% = xCol %>" class="<% cwStr(cfIIf(xEditableMeisai, "", "nodisp")) %>">
                    <input type="text" id="strRestTime<% = xRestIdx %>_F_<% = xRow %>_<% = xCol %>" class="txtNum5 txt_center restTime timeFrom" maxlength="5" value="<% cwStr(xRestTimeF) %>"
                     onkeyup="if (window.event.keyCode==13) {asMoveInputTimeFocus(<% cwStr(xRestIdx) %>, true, <% cwStr(xRow) %>, <% cwStr(xCol) %>);}" style="<% cwStr(xTextStyle) %>"
                     onfocus="asOnFocusInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)"
                     onblur="asOnBlurInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)">
                     ～ 
                    <input type="text" id="strRestTime<% = xRestIdx %>_T_<% = xRow %>_<% = xCol %>" class="txtNum5 txt_center restTime timeTo" maxlength="5" value="<% cwStr(xRestTimeT) %>"
                     onkeyup="if (window.event.keyCode==13) {asMoveInputTimeFocus(<% cwStr(xRestIdx) %>, false, <% cwStr(xRow) %>, <% cwStr(xCol) %>);}" style="<% cwStr(xTextStyle) %>"
                     onfocus="asOnFocusInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)"
                     onblur="asOnBlurInputTime(this, <% cwStr(xRow) %>, <% cwStr(xCol) %>)">
                </div>
                <span id="lblRestTime<% = xRestIdx %>_<% = xRow %>_<% = xCol %>" class="<% cwStr(cfIIf(xEditableMeisai, "nodisp", "")) %>"><% cwStr(xLabelRestTime) %></span>
            </td>
            <td style="font-size: <% cwStr(xRestSymbolSize) %>pt;" nowrap>
                <% If aparrJugyoinDayTbl(P_CON_IDX_SETTING_KUBUN, xCol, xRow) = P_CON_SETTING_KUBUN_DISABLED Then %>
                &nbsp;
                <% Else %>
                <span id="lblRestSymbol<% = xRestIdx %>_<% = xRow %>_<% = xCol %>" class="<% cwStr(xRestSymbolClass) %>"><% cwStr(xRestSymbol) %></span>
                <% End If %>
            </td>
        </tr>
        <%
            Next
        %>
        </tbody>
        </table>
    </td>
    <%
        Next
    %>
    <%
        If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
    %>
    <td class="<% = cfIIf(CLng(aparrJugyoinTbl(P_CON_JUGYOIN_OUEN_FLAG, xRow)) = 1, P_CON_SETTING_CLASS_OUEN, P_CON_SETTING_CLASS_INPUT) %> cell_jugyoin cell_left cell_RightJugyoinName"
     style="height:<% = xHeight %>px;">
        <% cwStr(aparrJugyoinTbl(P_CON_JUGYOIN_NAME, xRow)) %>
    </td>
    <%
        End If
    %>
</tr>
<%
    Next
End Sub


Function afGetPatternHtml(ByVal vRow, ByVal vCol)
'************************************************************************
'*  関数名      : Function afGetPatternHtml()
'*  機能概要    : 右下データ(シフトパターンデータ)中の１セル中のHTMLテキスト
'*  引数        : ByVal vRow : 行INDEX(従業員と対応)
'*              : ByVal vCol : 列INDEX(日付と対応)
'*  戻り値      : １セル中のHTMLテキスト
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xWorkKubun
    Dim xPattern_Cd
    Dim xWorktime_F
    Dim xWorktime_T
    Dim xKeyOuen
    Dim xResult
    Dim xIdx
    xResult = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY
    xWorkKubun  = aparrJugyoinDayTbl(P_CON_IDX_WORK_KUBUN, vCol, vRow)
    xPattern_Cd = aparrJugyoinDayTbl(P_CON_IDX_PATTERN_CD, vCol, vRow)
    xWorktime_F = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_F, vCol, vRow)
    xWorktime_T = aparrJugyoinDayTbl(P_CON_IDX_WORKTIME_T, vCol, vRow)
    xKeyOuen = CStr(aparrJugyoinTbl(P_CON_JUGYOIN_CODE, vRow)) & "_" & aparrDateTbl(0, vCol)
    If xWorktime_F = "" Then
        If aparrJugyoinDayTbl(P_CON_IDX_OUEN_FLAG, vCol, vRow) = 1 Then
            xResult = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY  '応援（入）従業員（※該当日に当該店舗での勤務無し）
        Else
            If apdicJugyoinDayOuenTbl.Exists(xKeyOuen) Then
                xResult = P_CON_WORK_SYMBOL_OUEN        '応援（出）従業員（※該当日に当該店舗での勤務無し）
            Else
                If xWorkKubun = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY Then
                    xResult = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY
                Else
                    xResult = P_CON_WORK_SYMBOL_HOLIDAY
                End If
            End If
        End If
    Else
        If xPattern_Cd = 0 Then
            Select Case apintInputMethod
            Case P_CON_INPUT_METHOD_SHIFT_PATTERN
                xResult = Replace(xWorktime_F, ":", "<br>")
            Case P_CON_INPUT_METHOD_TIME_HHMM
                xResult = P_CON_WORK_SYMBOL_FREELY_INPUT
            End Select
        Else
            For xIdx = 0 To apintPatternCnt - 1
                If xPattern_Cd = CLng(aparrPatternTbl(0, xIdx)) Then
                    If CStr(aparrPatternTbl(3, xIdx)) = xWorktime_F And CStr(aparrPatternTbl(4, xIdx)) = xWorktime_T Then
                        xResult = aparrPatternTbl(2, xIdx)
                    Else
                        xResult = "(" & aparrPatternTbl(2, xIdx) & ")"
                    End If
                    Exit For
                End If
            Next
        End If
    End If
    afGetPatternHtml = xResult
End Function
%>
