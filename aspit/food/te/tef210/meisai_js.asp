<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.14  セレクトボックス消滅バグ対応 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.8.20  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
    
    '--------------------------------------------------
    ' 明細画面JS関数
    ' (必要な関数を追加・削除してください)
    '--------------------------------------------------
    If apintFcMode = G_CON_FC_MODE_SEE Then
        '企業セレクトを使用？
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
    End If
    If apintFcMode <> G_CON_FC_MODE_NORMAL Or Not(apblnIsTenpo) Then
        '店舗セレクトボックスを利用
        Call csIncludeTenpoSelectHeader_Param("intTenpo", apblnConst_DebugMode)
        '店舗検索レイヤーを利用
        Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
    '部署セレクトボックスを利用
    Call csIncludeBushoSelectHeader_Param("intBusho",apblnConst_DebugMode)
    '管理区分セレクトボックスを利用
    Call csIncludeKanriKubunSelectHeader_Param("intKanrikubun1", apblnConst_DebugMode)
    Call csIncludeKanriKubunSelectHeader_Param("intKanrikubun2", apblnConst_DebugMode)
    Call csIncludeKanriKubunSelectHeader_Param("intKanrikubun3", apblnConst_DebugMode)
    '従業員検索レイヤーを利用
    Call csIncludeJugyoinSearchHeader_Param(False, apblnConst_DebugMode, True, True)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apCopyFromDate;
var apCopyToDate;
var apstrCopyBase_To;
var apKintaiKihon;
var apMeisaiSearchResult;
var apMeisaiSearchKintaiKihon;
var apJugyoinColumnVisibility = {};<%'従業員列項目の表示状態管理テーブル'%>
var apSyncStatusTable = {<% = P_CON_SYNC_TYPE_DAY %>:{},<% = P_CON_SYNC_TYPE_JYUGYOIN %>:{},<% = P_CON_SYNC_TYPE_REST_APPLY %>:{}};
var apModifyMeisaiFlag = false;

$(function(){
    <%'ParameterObj取得 '%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("intTargetKikanKubun");
    apKensakuParameter.addCookieDef("intJugyoinKubun");
    apKensakuParameter.addCookieDef("intAgeKubun");
    apKensakuParameter.addCookieDef("intInputMethod");
    apKensakuParameter.addCookieDef("intInputDirection");
    apKensakuParameter.addCookieDef("intInputRestTime");
    apKensakuParameter.addCookieDef("blnShowTotalInfo");
    apKensakuParameter.addCookieDef("blnShowDailySum");
    apKensakuParameter.addCookieDef("blnShowSumNumber");
    apKensakuParameter.addCookieDef("blnShowRequiredNumber");
    apKensakuParameter.addCookieDef("blnShowSumHour");
    apKensakuParameter.addCookieDef("blnCalculateTiming");
    apKensakuParameter.addCookieDef("intDispTypeCopyTo");
    apKensakuParameter.addCookieDef("intSortOrder");

    <%'DateObj取得 '%>
    apCopyFromDate = cfCreateDateObj("dateCopyFromDate", "年月日From");
    apCopyFromDate.setWeekNameFunc = apCopyFromDate.setWeekName
    apCopyFromDate.setWeekName = asChangeTargetKikanDate;
    apCopyToDate = cfCreateDateObj("dateCopyToDate", "複写先年月日From");
    apCopyToDate.setWeekNameFunc = apCopyToDate.setWeekName
    apCopyToDate.setWeekName = asChangeCopyToDate;
    
    //---------------------------------------------------
    // 画像ボタン押下イベントに処理をバインド
    //---------------------------------------------------
    $("img.img_button").live("click", function(){
        
        <%'全画像ボタンをdisabled化 '%>
        $(".img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>
                <%'一番上にスクロールさせる'%>
                $(window).scrollTop(0);
                
                <%'入力検索条件を検証する'%>
                if (!afValidateInput()) {
                    break;
                }
                
                <%'クッキー値保存'%>
                apKensakuParameter.saveCookie();
                
                <%'検索実行'%>
                asMeisaiSearch();
                break;
            case "imgCopyFromDate_Calender": <%' 『対象期間(From)』（カレンダー） '%>
                apCopyFromDate.showCalendar();
                break;
            case "imgCopyToDate_Calender":  <%' 『複写先年月日』（カレンダー） '%>
                apCopyToDate.showCalendar();
                break;
            case "imgReset":    <%' 『入力リセット』（ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    asInitialize(true);
                }
                break;
            case "imgMinimizePattern":  <%'『パターンを隠す』（ボタン） '%>
                asChangePatternTable();
                break;
            case "imgReCaluculation":  <%'『再計算』（ボタン） '%>
                asReCaluculation();
                break;
            case "imgPreviewMonthShiftReport":  <%'『期間シフト表を出力』（ボタン） '%>
                asPdf_ter220_1();
                break;
            case "imgPreviewApplyShiftList":    <%'『シフト申請一覧を出力』（ボタン） '%>
                asPdf_tef050_1();
                break;
            case "imgReflectAllApply":  <%'『申請（休暇）一括反映』（ボタン） '%>
                if (!confirm("設定されているシフト時間が休暇申請に変わります。よろしいですか？")) {
                    break;
                }
                asReflectAllApply();
                break;
            case "imgDisplayAll":  <%'『全項目表示』（ボタン） '%>
                asShowAllColumn();
                break;
            case "imgCloseMeisai_JugyoinKubun":  <%'『(明細の)閉じる』（ボタン） '%>
                asToggleColumn("JugyoinKubun", false);
                break;
            case "imgCloseMeisai_JugyoinCode":  <%'『(明細の)閉じる』（ボタン） '%>
                asToggleColumn("JugyoinCode", false);
                break;
            case "imgCloseMeisai_Nenshosha":  <%'『(明細の)閉じる』（ボタン） '%>
                asToggleColumn("Nenshosha", false);
                break;
            case "imgCloseMeisai_KanriKubun":  <%'『(明細の)閉じる』（ボタン） '%>
                asToggleColumn("KanriKubun", false);
                break;
            case "imgCloseMeisai_ShiftRank":  <%'『(明細の)閉じる』（ボタン） '%>
                asToggleColumn("ShiftRank", false);
                break;
            case "imgCloseMeisai_Hyouka":  <%'『(明細の)閉じる』（ボタン） '%>
                asToggleColumn("Hyouka", false);
                break;
            case "imgCmdBackToPreURL":  <%'『戻る』（コマンド）'%>
                frmBackToPrePage.submit();
                break;
            case "imgCmdUpdate":        <%'『更新』（コマンド） '%>
            case "imgCmdUpdateAndShow": <%'『更新して再表示』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
                
                <%'明細更新実行 '%>
                asUpdate_Meisai(xName);
                break;
            case "imgInitialize_ShiftOfDay":  <%'『初期表示の情報に戻す』（ボタン） '%>
                if (confirm("初期表示の情報に戻してよろしいですか？")) {
                    asInitialize_ShiftOfDay(true, true);
                }
                break;
            case "imgReset_ShiftOfDay":    <%' 『入力リセット』（ボタン） '%>
                if (confirm("入力内容をリセットしてよろしいですか？")) {
                    asInitialize_ShiftOfDay(true);
                }
                break;
            case "imgSetting_ShiftOfDay":  <%'『設定』（ボタン） '%>
                <%'一番上にスクロールさせる'%>
                $(window).scrollTop(0);
                
                <%'入力検索条件を検証する'%>
                if (!afValidateInput_ShiftOfDay()) {
                    break;
                }
                
                <%'レイヤ情報反映処理実行 '%>
                asSetting_ShiftOfDay();
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $(".img_button").prop("disabled", false);
        
    });
    apKintaiKihon = <% Call asCreateJSON_KintaiKihon() %>;
    
    <%'処理区分'%>
    $("input[name=intExecKubun]").click(asChangeExecKubun);
    <%'対象期間区分'%>
    $("input[name=intTargetKikanKubun]").click(asChangeTargetKikanKubun);
    <%'カレンダーの設定'%>
    $("#dateCopyFromDate_Y, #dateCopyFromDate_M, #dateCopyFromDate_D, #strCopyFromDays").change(asChangeTargetKikanDate);
    $("#dateCopyToDate_Y, #dateCopyToDate_M, #dateCopyToDate_D, #strCopyFromDays").change(asChangeCopyToDate);
    <%'月度変更時'%>
    $("#dateCopyFromGatsudo_Y, #dateCopyFromGatsudo_M, #dateCopyToGatsudo_Y, #dateCopyToGatsudo_M").change(asChangeGatsudo);
    $("input[name=intJugyoinKubun]").click(asChangeGatsudo);
    <% If Not(apblnIsTenpo) Then %>
    <%'店舗セレクト変更時'%>
    $("#intTenpo").change(asLoadKintaiKihon);
    <% End If %>
    <%'入力方法区分変更時'%>
    $("input[name=intInputMethod]").change(asChangeInputMethod);
    <%'画面表示'%>
    $("input[name=intEditableType]").click(asChangeEditableType);
    <%'従業員CD変更時・フォーカスロスト時'%>
    $("#strJugyoinCd").change(function(){$("#strJugyoinLabel").empty();});
    $("#strJugyoinCd").blur(function(){cfConvertToHankaku_jQueryObj($("#strJugyoinCd"));});
    <%'勤務区分セレクト変更時'%>
    $("#intWorkKubun_ShiftOfDay").change(asChangeWorkKubun_ShiftOfDay);
    <%'シフトパターンセレクト変更時'%>
    $("#intShiftPattern_ShiftOfDay").change(asChangeShiftPattern_ShiftOfDay);
    <%'シフト時間テキスト変更時'%>
    $("#strWorkTime_F_ShiftOfDay, #strWorkTime_T_ShiftOfDay").change(function(){apRequireConfirm = true;});
    <%'ウィンドウリサイズ時'%>
    asResizeMeisai.timer = false;
    $(window).resize(asOnWindowResize);
    
    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    $("#strJugyoinLabel").text("");
    <% If apintPageMove = 0 Then %>
    <%'クッキー値の適用 '%>
    $("input[name=intTargetKikanKubun]").val([csLoadCookie("intTargetKikanKubun", <% = apintTargetKikanKubun %>)]);
    $("input[name=intJugyoinKubun]").val([csLoadCookie("intJugyoinKubun", <% = apintJugyoinKubun %>)]);
    $("input[name=intAgeKubun]").val([csLoadCookie("intAgeKubun", <% = apintAgeKubun %>)]);
    $("input[name=intInputMethod]").val([csLoadCookie("intInputMethod", <% = apintInputMethod %>)]);
    $("input[name=intInputDirection]").val([csLoadCookie("intInputDirection", <% = apintInputDirection %>)]);
    $("input[name=intInputRestTime]").val([csLoadCookie("intInputRestTime", "<% = apintInputRestTime %>")]);
    $("#blnShowTotalInfo").prop("checked", (csLoadCookie("blnShowTotalInfo", <% = cfIIf(apblnShowTotalInfo, "1", "0") %>) == "1"));
    $("#blnShowDailySum").prop("checked", (csLoadCookie("blnShowDailySum", csLoadCookie("blnShowPersons", <% = cfIIf(apblnShowDailySum, "1", "0") %>)) == "1"));
    $("#blnShowSumNumber").prop("checked", (csLoadCookie("blnShowSumNumber", <% = cfIIf(apblnShowSumNumber, "1", "0") %>) == "1"));
    $("#blnShowRequiredNumber").prop("checked", (csLoadCookie("blnShowRequiredNumber", <% = cfIIf(apblnShowRequiredNumber, "1", "0") %>) == "1"));
    $("#blnShowSumHour").prop("checked", (csLoadCookie("blnShowSumHour", <% = cfIIf(apblnShowSumHour, "1", "0") %>) == "1"));
    $("#blnCalculateTiming").prop("checked", (csLoadCookie("blnCalculateTiming", <% = cfIIf(apblnCalculateTiming, "1", "0") %>) == "1"));
    $("input[name=intDispTypeCopyTo]").val([csLoadCookie("intDispTypeCopyTo", <% = apintDispTypeCopyTo %>)]);
    $("input[name=intSortOrder]").val([csLoadCookie("intSortOrder", <% = apintSortOrder %>)]);
    <% End If %>
    <%'表示制御 '%>
    asChangeExecKubun();
    asChangeTargetKikanKubun();
    asChangeTargetKikanDate();
    asChangeCopyToDate();
    apCopyToDate.setWeekNameFunc();
    asChangeGatsudo();
    asChangeInputMethod();
    
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        <% If apintPageMove > 0 Then %>
        <%'画面遷移時は検索を実行'%>
        afAjaxWaitShow();
        window.setTimeout(function() {
            apKensakuParameter.saveCookie();
            if (!afShowMeisai($("#idJsonArea_MeisaiSearch").text())) {
                <%'明細表示エラー'%>
                asConsoleLog("画面遷移時検索エラー");
            }
            asToggleDivKensaku(false);
            $("img[name=imgCmdBackToPreURL]").toggle(<% cwStr(cfIIf(apintPageMove = 1, "true", "false")) %>);
            csSetCommandWidth();
            afAjaxWaitHide();
        }, 1);
        <% End If %>
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function afValidateInput() {
    var xintTargetKikanKubun = $("input[name=intTargetKikanKubun]:checked").val() - 0;
    var xintInputMethod = $("input[name=intInputMethod]:checked").val() - 0;
    var xintInputRestTime = $("input[name=intInputRestTime]:checked").val() - 0;
    var xintTargetDays = $("#strCopyFromDays").val() - 0;
    var $xCode = $("#strJugyoinCd");
    <%'対象期間区分：休憩入力チェック'%>
    if ($xCode.val() === "") {
        if (xintInputMethod == <% = P_CON_INPUT_METHOD_TIME_HHMM %> && xintInputRestTime > <% = P_CON_INPUT_REST_TIME_NONE %>) {
            if ((xintTargetKikanKubun === <% = P_CON_KIKAN_KUBUN_GATSUDO %>) || (xintTargetKikanKubun === <% = P_CON_KIKAN_KUBUN_RANGE %> && xintTargetDays > 16)) {
                alert("休憩時間を入力する場合、対象期間は１６日間以内で指定してください。");
                csFocus($("input[name=intTargetKikanKubun]:checked"));
                return false;
            }
        }
    }
    if (xintTargetKikanKubun === <% = P_CON_KIKAN_KUBUN_GATSUDO %>) {
        if ($("input[name=intExecKubun]:checked").val() === "<% = P_CON_EXEC_KUBUN_COPY %>") {
            <%'対象期間(月度)：重複チェック '%>
            var $xFromY = $("#dateCopyFromGatsudo_Y");
            var $xFromM = $("#dateCopyFromGatsudo_M");
            var $xToY = $("#dateCopyToGatsudo_Y");
            var $xToM = $("#dateCopyToGatsudo_M");
            var xintShimeDay = apKintaiKihon.intShimeDay;
            var xintGatsudoFlg = apKintaiKihon.intGatsudoFlg;
            if ($("input[name=intJugyoinKubun]:checked").val() == "<%=P_CON_JUGYOIN_KUBUN_PA%>") {
                xintShimeDay = apKintaiKihon.intShimeDay_PA;
                xintGatsudoFlg = apKintaiKihon.intGatsudoFlg_PA;
            }
            var xstrGetsudoDate = cfGetGetudoDate($xToY.val()+"/"+$xToM.val() + "/01", xintShimeDay, xintGatsudoFlg);
            var xintGatsudoDay = moment(xstrGetsudoDate.substr(0, 10), "YYYY/MM/DD").endOf("month").date();
            var xMomentFrom = moment($("input[name=strCopyFromDateKubun]:checked").val(), "YYYY/MM/DD");
            var xCopyBase_From = xMomentFrom.format("YYYY/MM/DD");
            var xCopyBase_To = xMomentFrom.add(xintGatsudoDay - 1, "days").format("YYYY/MM/DD");
            var xCopyTo_From = xstrGetsudoDate.substr(0, 10);
            var xCopyTo_To = xstrGetsudoDate.substr(10);
            if (xCopyBase_To >= xCopyTo_From && xCopyBase_From <= xCopyTo_To) {
                alert(cfReplaceMessage(MSG_ERR016, "複写元と複写先"));
                csFocus($xFromY);
                return false;
            }
        }
    } else {
        <%'対象期間(年月日)：日付妥当性チェック・重複チェック '%>
        var $xFromY = $("#dateCopyFromDate_Y");
        var $xFromM = $("#dateCopyFromDate_M");
        var $xFromD = $("#dateCopyFromDate_D");
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
        }
        if ($("input[name=intExecKubun]:checked").val() === "<% = P_CON_EXEC_KUBUN_COPY %>") {
            var $xToY = $("#dateCopyToDate_Y");
            var $xToM = $("#dateCopyToDate_M");
            var $xToD = $("#dateCopyToDate_D");
            if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
                return false;
            }
            var xCopyBase_From = $xFromY.val()+"/"+$xFromM.val()+"/"+$xFromD.val();
            var xCopyTo_From = $xToY.val()+"/"+$xToM.val()+"/"+$xToD.val();
            if (apstrCopyBase_To >= xCopyTo_From && xCopyBase_From <= apstrCopyTo_To) {
                alert(cfReplaceMessage(MSG_ERR016, "複写元と複写先"));
                csFocus($xFromY);
                return false;
            }
        }
    }
    if ($xCode.val() !== "") {
        <%'従業員コード：コードチェック'%>
        if (!cfValidateIsCode_jQueryObj($xCode)) {
            return false;
        }
        if (!cfValidateIsNumeric2_jQueryObj($xCode, 8, 0)) {
            return false;
        }
    }
    if (xintTargetKikanKubun !== <% = P_CON_KIKAN_KUBUN_GATSUDO %> && $("input[name=intExecKubun]:checked").val() === "<% = P_CON_EXEC_KUBUN_COPY %>") {
        var xMomentFrom = moment(xCopyBase_From);
        var xMomentTo = moment(xCopyTo_From);
        if (xMomentFrom.weekday() !== xMomentTo.weekday()) {
            if (!confirm("複写元年月日と複写先年月日の曜日が違いますが\n複写処理を行ってもよろしいですか？")) {
                return false;
            }
        }
    }
    if (apModifyMeisaiFlag) {
        if (!confirm(MSG_COMF010)) {
            return false;
        }
    }
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    if (vFlg) {
        $("#idSearchLayer").attr("title","検索条件を閉じる")
                           .attr("alt","検索条件を閉じる")
                           .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>");
    } else {
        $("#idSearchLayer").attr("title","検索条件を開く")
                           .attr("alt","検索条件を開く")
                           .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>");
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeExecKubun
'*  機能概要    : 処理区分の変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeExecKubun() {
    if ($("input[name=intExecKubun]:checked").val() === "<% = P_CON_EXEC_KUBUN_COPY %>") {
        $("#cellHeaderTargetKikan").attr("rowspan", 1);
        $(".TargetKikanArea_Copy").show();
    } else {
        $("#cellHeaderTargetKikan").attr("rowspan", 2);
        $(".TargetKikanArea_Copy").hide();
    }
    asChangeTargetKikanKubun();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeTargetKikanKubun
'*  機能概要    : 対象期間区分の変更時処理（月度・年月日を規定値に変更）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
var apblnExecKubunCopyOld = (<% = apintExecKubun %> === <% = P_CON_EXEC_KUBUN_COPY %>);
var apblnTargetKikanGatsudoOld = (<% = apintTargetKikanKubun %> === <% = P_CON_KIKAN_KUBUN_GATSUDO %>);
function asChangeTargetKikanKubun() {
    var xblnExecKubunCopy = (($("input[name=intExecKubun]:checked").val() - 0) === <% = P_CON_EXEC_KUBUN_COPY %>);
    var xintTargetKikanKubun = $("input[name=intTargetKikanKubun]:checked").val() - 0;
    var xblnTargetKikanGatsudo = (xintTargetKikanKubun === <% = P_CON_KIKAN_KUBUN_GATSUDO %>);
    apCopyFromDate.name = (xblnExecKubunCopy ? "複写元年月日From": "年月日From");
    $("span.TargetKikanArea").hide();
    $("#idTargetKikanToArea").toggle(!xblnExecKubunCopy && !xblnTargetKikanGatsudo);
    $("#idCopyToDateToArea").toggle(xblnExecKubunCopy && !xblnTargetKikanGatsudo);
    switch(xintTargetKikanKubun) {
    case <% = P_CON_KIKAN_KUBUN_GATSUDO %>:
        $("span.TargetKikanArea_<% = P_CON_KIKAN_KUBUN_GATSUDO %>").show();
        break;
    case <% = P_CON_KIKAN_KUBUN_RANGE_7DAY %>:
        $("span.TargetKikanArea_<% = P_CON_KIKAN_KUBUN_RANGE %>").show();
        $("#strCopyFromDays").hide();
        $("#lblCopyFromDays").show();
        $("#lblCopyFromDays").text("7");
        break;
    case <% = P_CON_KIKAN_KUBUN_RANGE_14DAY %>:
        $("span.TargetKikanArea_<% = P_CON_KIKAN_KUBUN_RANGE %>").show();
        $("#strCopyFromDays").hide();
        $("#lblCopyFromDays").show();
        $("#lblCopyFromDays").text("14");
        break;
    case <% = P_CON_KIKAN_KUBUN_RANGE %>:
        $("span.TargetKikanArea_<% = P_CON_KIKAN_KUBUN_RANGE %>").show();
        $("#strCopyFromDays").show();
        $("#lblCopyFromDays").hide();
        break;
    }
    $("#intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_ALL%>").prop("disabled", false);
    if (xblnTargetKikanGatsudo) {
        if (!apKintaiKihon.blnSingleSetting) {
            $("#intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_ALL%>").prop("disabled", true);
            if ($("input[name=intJugyoinKubun]:checked").val() == "<%=P_CON_JUGYOIN_KUBUN_ALL%>") {
                $("input[name=intJugyoinKubun]").val(["<%=P_CON_JUGYOIN_KUBUN_SHAIN%>"]);
            }
        }
    }
    if (apblnExecKubunCopyOld !== xblnExecKubunCopy || (apblnTargetKikanGatsudoOld !== xblnTargetKikanGatsudo)) {
        if (xblnTargetKikanGatsudo) {
            if (xblnExecKubunCopy) {
                $("#dateCopyFromGatsudo_Y").val($("#default_dateCopyFromGatsudo_Y").val());
                $("#dateCopyFromGatsudo_M").val($("#default_dateCopyFromGatsudo_M").val());
                $("#dateCopyToGatsudo_Y").val($("#default_dateCopyToGatsudo_Y").val());
                $("#dateCopyToGatsudo_M").val($("#default_dateCopyToGatsudo_M").val());
            } else {
                $("#dateCopyFromGatsudo_Y").val($("#default_dateTargetGatsudo_Y").val());
                $("#dateCopyFromGatsudo_M").val($("#default_dateTargetGatsudo_M").val());
            }
        } else {
            if (xblnExecKubunCopy) {
                $("#dateCopyFromDate_Y").val($("#default_dateCopyFromDate_Y").val());
                $("#dateCopyFromDate_M").val($("#default_dateCopyFromDate_M").val());
                $("#dateCopyFromDate_D").val($("#default_dateCopyFromDate_D").val());
                $("#dateCopyToDate_Y").val($("#default_dateCopyToDate_Y").val());
                $("#dateCopyToDate_M").val($("#default_dateCopyToDate_M").val());
                $("#dateCopyToDate_D").val($("#default_dateCopyToDate_D").val());
            } else {
                $("#dateCopyFromDate_Y").val($("#default_dateTargetDate_Y").val());
                $("#dateCopyFromDate_M").val($("#default_dateTargetDate_M").val());
                $("#dateCopyFromDate_D").val($("#default_dateTargetDate_D").val());
            }
        }
    }
    if (xblnTargetKikanGatsudo) {
        asChangeGatsudo();
    } else {
        asChangeTargetKikanDate();
        if (xblnExecKubunCopy) {
            asChangeCopyToDate();
        }
    }
    apblnExecKubunCopyOld = xblnExecKubunCopy;
    apblnTargetKikanGatsudoOld = xblnTargetKikanGatsudo;
}
<%'
'************************************************************************
'*  JS関数名    : asChangeTargetKikanDate
'*  機能概要    : 対象期間(From)の変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeTargetKikanDate() {
    apCopyFromDate.setWeekNameFunc();
    var xintTargetKikanKubun = $("input[name=intTargetKikanKubun]:checked").val() - 0;
    var xMoment = moment(cfGetDateByKey("dateCopyFromDate"), "YYYY/MM/DD");
    var xDiff = $("#strCopyFromDays").val() - 1;
    switch(xintTargetKikanKubun) {
    case <% = P_CON_KIKAN_KUBUN_RANGE_7DAY %>:
        xDiff = 6;
        break;
    case <% = P_CON_KIKAN_KUBUN_RANGE_14DAY %>:
        xDiff = 13;
        break;
    }
    xMoment.add("days", xDiff);
    apstrCopyBase_To = xMoment.format("YYYY/MM/DD");
    $("#idTargetKikanTo").text(xMoment.format("YYYY年MM月DD日(ddd)"));
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCopyToDate
'*  機能概要    : 複写先年月日の変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeCopyToDate() {
    apCopyToDate.setWeekNameFunc();
    var xintTargetKikanKubun = $("input[name=intTargetKikanKubun]:checked").val() - 0;
    var xMoment = moment(cfGetDateByKey("dateCopyToDate"), "YYYY/MM/DD");
    var xDiff = $("#strCopyFromDays").val() - 1;
    switch(xintTargetKikanKubun) {
    case <% = P_CON_KIKAN_KUBUN_RANGE_7DAY %>:
        xDiff = 6;
        break;
    case <% = P_CON_KIKAN_KUBUN_RANGE_14DAY %>:
        xDiff = 13;
        break;
    }
    xMoment.add("days", xDiff);
    apstrCopyTo_To = xMoment.format("YYYY/MM/DD");
    $("#idCopyToDateTo").text(xMoment.format("YYYY年MM月DD日(ddd)"));
}
<%'
'************************************************************************
'*  JS関数名    : asChangeGatsudo
'*  機能概要    : 月度の変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeGatsudo() {
    var xintShimeDay = apKintaiKihon.intShimeDay;
    var xintGatsudoFlg = apKintaiKihon.intGatsudoFlg;
    if ($("input[name=intJugyoinKubun]:checked").val() == "<%=P_CON_JUGYOIN_KUBUN_PA%>") {
        xintShimeDay = apKintaiKihon.intShimeDay_PA;
        xintGatsudoFlg = apKintaiKihon.intGatsudoFlg_PA;
    }
    var xCopyToGatsudo = $("#dateCopyToGatsudo_Y").val() + "/" + $("#dateCopyToGatsudo_M").val() + "/01";
    var xstrGetsudoDate = cfGetGetudoDate(xCopyToGatsudo, xintShimeDay, xintGatsudoFlg);
    var xMoment = moment(xstrGetsudoDate.substr(0, 10), "YYYY/MM/DD");
    $("#idCopyToDate").text(xMoment.format("YYYY/MM/DD(ddd)"));
    var xWeekday = xMoment.weekday();
    var xCopyFromGatsudo = $("#dateCopyFromGatsudo_Y").val() + "/" + $("#dateCopyFromGatsudo_M").val() + "/01";
    var xstrGetsudoDate = cfGetGetudoDate(xCopyFromGatsudo, xintShimeDay, xintGatsudoFlg);
    var xMoment = moment(xstrGetsudoDate.substr(0, 10), "YYYY/MM/DD");
    for (var xIdx = 0; xIdx < 7 ; xIdx++) {
        if (xWeekday == xMoment.weekday()) {
            break;
        }
        xMoment.add("days", 1);
    }
    $("#strCopyFromDateKubun_Toushu").val(xMoment.format("YYYY/MM/DD"));
    $("#lblCopyFromDateKubun_Toushu").text(xMoment.format("YYYY/MM/DD(ddd)"));
    xMoment.add("weeks", -1);
    $("#strCopyFromDateKubun_Zenshu").val(xMoment.format("YYYY/MM/DD"));
    $("#lblCopyFromDateKubun_Zenshu").text(xMoment.format("YYYY/MM/DD(ddd)"));
}

<%'
'************************************************************************
'*  JS関数名    : asLoadKintaiKihon
'*  機能概要    : 勤怠基本マスタ情報取得処理(ajax)
'*  引数        : 無し
'*  備考        : 店舗名セレクト変更時呼び出される
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asLoadKintaiKihon() {
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asLoadKintaiKihon");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    $.ajax({
        url: "../tef210/kintaiKihon_ajax.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text);
            try {
                apKintaiKihon = $.parseJSON(text);
                $("#intShimeDay").val(apKintaiKihon.intShimeDay);
                $("#intGatsudoFlg").val(apKintaiKihon.intGatsudoFlg);
                $("#intShimeDay_PA").val(apKintaiKihon.intShimeDay_PA);
                $("#intGatsudoFlg_PA").val(apKintaiKihon.intGatsudoFlg_PA);
                $("#strShiftBeginTime").val(apKintaiKihon.strShiftBeginTime);
                $("#intTimeDisp").val(apKintaiKihon.intTimeDisp);
                $("#intFlagManageBusho").val(apKintaiKihon.intFlagManageBusho);
                asChangeTargetKikanKubun();
                asChangeGatsudo();
            } catch (e) {
                asShowMessage("<%= MSG_ERR001%>");
                asConsoleLog(e);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asCreateOptions_WorkKubun
'*  機能概要    : 勤務区分セレクトの作成処理
'*  引数        : vId : セレクトのID
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.14  セレクトボックス消滅バグ対応 by 吉村
'************************************************************************
%>
function asCreateOptions_WorkKubun(vId) {
    <%
    'HTMLタグのイメージ'
    '<select id="intWorkKubun_ShiftOfDay" class="sel_100per">'
    '    <option value="0" selected>通常</option>'
    '    <option value="1">休出</option>'
    '    <option value="2">公休</option>'
    '    …'
    '    <option value="9">特別休暇</option>'
    '</select>'
    %>
    var $xSelect = $("#" + vId);
    $xSelect.prop("disabled", true);
    $xSelect.empty();
    for (var xRow = 0; xRow < apKintaiKihon.WORK_KUBUN_CNT; xRow++) {
        var xWorkKubun = apKintaiKihon.workKubun[xRow];
        var $xOption = $("<option>", {"value": xWorkKubun.workKubun, "text": xWorkKubun.workKubunName});
        if (xRow == 0) {
            $xOption.prop("selected", "selected");
        }
        $xSelect.append($xOption);
    }
    $xSelect.prop("disabled", false);
}
<%'
'************************************************************************
'*  JS関数名    : asChangeInputMethod
'*  機能概要    : 入力方法区分の変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function asChangeInputMethod() {
    var xintInputMethod = $("input[name=intInputMethod]:checked").val() - 0;
    switch(xintInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        $("input[name=intInputDirection], input[name=intInputRestTime]").prop("disabled", true);
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        $("input[name=intInputDirection], input[name=intInputRestTime]").prop("disabled", false);
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : divMeisaiではなくdivResult_MeisaiSearchにロード。
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdUpdateAndShow]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();

    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    $("#divResult_MeisaiSearch").empty();
    $("#divResult_MeisaiSearch").load
        (  "../tef210/meisai_ajax_search.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}
function asMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        if (!afShowMeisai($("#idJsonArea_MeisaiSearch").text())) {
            <%'明細表示エラー・F12開発者ツールのコンソールにレスポンスを出力 '%>
            asConsoleLog(text, "asMeisaiSearch");
            if (text.length > 1024) {
                asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
            }
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<%= MSG_ERR001%>");
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%'

'******
'*----- 明細画面周辺関数
'******



'************************************************************************
'*  JS関数名    : afShowMeisai
'*  機能概要    : 明細の表示処理
'*  引数        : vJsonText : 明細データ
'*  戻り値      : 表示が正常終了した場合true
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afShowMeisai(vJsonText) {
    try {
        apMeisaiSearchResult = $.parseJSON(vJsonText);
        switch (apMeisaiSearchResult.intResultCode) {
        case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
            <%'検索処理正常・処理続行'%>
            apModifyMeisaiFlag = false;
            break;
        case <% = G_CON_RESULT_CODE_NO_DATA %>:
            <%'データ無し'%>
            asShowMessage("<%= MSG_INF007 %>");
            return false;
        default:
            <%' エラー '%>
            asShowMessage("<%= MSG_ERR001 %>");
            return false;
        }
        <%'apKintaiKihonをディープコピー'%>
        apMeisaiSearchKintaiKihon = {
             intShimeDay         : apKintaiKihon.intShimeDay
            ,intGatsudoFlg       : apKintaiKihon.intGatsudoFlg
            ,intShimeDay_PA      : apKintaiKihon.intShimeDay_PA
            ,intGatsudoFlg_PA    : apKintaiKihon.intGatsudoFlg_PA
            ,blnSingleSetting    : apKintaiKihon.blnSingleSetting
            ,intWorkMarumeMinute : apKintaiKihon.intWorkMarumeMinute
            ,intLeaveMarumeMinute: apKintaiKihon.intLeaveMarumeMinute
            ,intRestMarumeMinute : apKintaiKihon.intRestMarumeMinute
            ,strShiftBeginTime   : apKintaiKihon.strShiftBeginTime
            ,WORK_KUBUN_CNT      : apKintaiKihon.WORK_KUBUN_CNT
            ,workKubun           : []
        }
        for (var xIdx = 0; xIdx < apMeisaiSearchKintaiKihon.WORK_KUBUN_CNT; xIdx++) {
            var xWorkKubun = apKintaiKihon.workKubun[xIdx];
            apMeisaiSearchKintaiKihon.workKubun.push({workKubun:xWorkKubun.workKubun,workKubunName:xWorkKubun.workKubunName,workKubunType:xWorkKubun.workKubunType});
        }
        $("#intShiftPattern_ShiftOfDay").prop("disabled", true).empty().prop("disabled", false);
        $("#intWorkKubun_ShiftOfDay").prop("disabled", true).empty().prop("disabled", false);
    } catch (e) {
        <%' ajaxエラー '%>
        asShowMessage("<%= MSG_ERR001%>");
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(e);
        return false;
    }
    <%'同期状態管理テーブル初期化'%>
    apSyncStatusTable = {<% = P_CON_SYNC_TYPE_DAY %>:{},<% = P_CON_SYNC_TYPE_JYUGYOIN %>:{},<% = P_CON_SYNC_TYPE_REST_APPLY %>:{}};
    <%'従業員表示列管理テーブル初期化'%>
    apJugyoinColumnVisibility = {};
    var xColumnNameList = ["JugyoinKubun", "JugyoinCode", "Nenshosha", "KanriKubun", "ShiftRank", "Hyouka"];
    for (var xIdx = 0; xIdx < xColumnNameList.length; xIdx++) {
        var xKey = "visible" + xColumnNameList[xIdx];
        var xSelector = "td.cell_" + xColumnNameList[xIdx];
        if (apMeisaiSearchResult[xKey]) {
            apJugyoinColumnVisibility[xKey] = (csLoadCookie(xKey, "1") == "1");
            $("td.cell_" + xColumnNameList[xIdx]).toggle(apJugyoinColumnVisibility[xKey]);
        }
    }
    <%'シフトパターンセレクトの作成'%>
    if (apMeisaiSearchResult.intInputMethod == <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>) {
        asCreateOptions_ShiftType("intShiftPattern", false);
    }
    <%'画面表示'%>
    if ($("#strJugyoinCd").val() != "") {
        $("#strJugyoinLabel").text(apMeisaiSearchResult.jugyoinDataList[0].shainName);
    }
    $("#idEditableTypeArea").toggle(apMeisaiSearchResult.intInputMethod == <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>);
    $("#divMeisai input[name=intEditableType]").val([<% = P_CON_EDITABLE_TYPE_CHECK_LINK %>]);
    asChangeEditableType();
    asTogglePatternTable(apMeisaiSearchResult.blnShowDailySum);
    $("img[name=imgCmdUpdate]").show();
    $("img[name=imgCmdUpdateAndShow]").show();
    $("#divMeisai").show();
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asOnWindowResize
'*  機能概要    : ウィンドウリサイズ時に明細リサイズイベントを予約する処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asOnWindowResize() {
    if ($("#divMeisai").css("display") === "block") {
        if (asResizeMeisai.timer !== false) {
            clearTimeout(asResizeMeisai.timer);
        }
        asResizeMeisai.timer = setTimeout(asResizeMeisai, 50);
    }
}
<%'
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
'************************************************************************
'*  JS関数名    : asResizeMeisai
'*  機能概要    : 明細のサイズ調整処理
'*  引数        : 無し
'*  備考        : ＰＣの場合SuperTableなので細かく制御する
'*              : ・全項目表示ボタンの位置調整
'*              : ・明細テーブルの高さ調整
'*              : ・スクロール用の高さ調整
'*              : ・総計情報・折り畳みヘッダの位置調整
'*              : ・データセルの幅調整
'*              : ・明細テーブルの幅調整
'*              : ・スクロール用の幅調整
'*              : ・その他の画面崩れ対応の調整
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14 by 吉村
'*              : Rev 24.8.20  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
function asResizeMeisai() {
    <%'明細テーブル高さ調整'%>
    var PATTERN_HEIGHT = 20;
    var SCROLL_SIZE = 17;
    var xRowCountVirticalSum;
    switch (apMeisaiSearchResult.intInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        xRowCountVirticalSum = apMeisaiSearchResult.PATTERN_COUNT + 1;
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        xRowCountVirticalSum = apMeisaiSearchResult.TIME_ZONE_COUNT;
        break;
    }
    if (apMeisaiSearchResult.blnShowSumNumber) {
        xRowCountVirticalSum += 1;
        if (apMeisaiSearchResult.intExecKubun == <% = P_CON_EXEC_KUBUN_COPY %>) {
            xRowCountVirticalSum += 1;
        }
    }
    if (apMeisaiSearchResult.blnShowRequiredNumber) {
        xRowCountVirticalSum += 1;
    }
    if (apMeisaiSearchResult.blnShowSumHour) {
        xRowCountVirticalSum += 1;
    }
    var xDisplayAllTop = 35;
    var xLimitHeight = (document.documentElement.scrollHeight || document.body.scrollHeight) - 330;
    if (apMeisaiSearchResult.intExecKubun == <% = P_CON_EXEC_KUBUN_REFER %> || apMeisaiSearchResult.intExecKubun == <% = P_CON_EXEC_KUBUN_COPY %>) {
        xDisplayAllTop += 23;
        xLimitHeight -= 13;
    }
    if (apMeisaiSearchResult.intInputMethod == <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>) {
        xDisplayAllTop += 35;
        xLimitHeight -= 35;
    }
    if (apMeisaiSearchResult.blnShowTotalInfo) {
        xDisplayAllTop += 38;
        xLimitHeight -= 28;
    }
    if (apMeisaiSearchResult.blnShowDailySum) {
        var xVirticalSumHeight = xRowCountVirticalSum * PATTERN_HEIGHT;
        xDisplayAllTop += xVirticalSumHeight;
        xLimitHeight -= xVirticalSumHeight;
    }
    if (xLimitHeight < apMeisaiSearchResult.MAX_CELL_HEIGHT) {
        xLimitHeight = apMeisaiSearchResult.MAX_CELL_HEIGHT;
    }
    var xBottomHeight = apMeisaiSearchResult.TOTAL_CELL_HEIGHT;
    if (xBottomHeight > xLimitHeight) {
        xBottomHeight = xLimitHeight;
    }
    <%'全項目表示ボタンの位置調整'%>
    $("#imgDisplayAll").css("top", xDisplayAllTop + "px");
    <%'右下スクロール用divの高さ'%>
    $("#divScroll").css("height", (xBottomHeight + SCROLL_SIZE) + "px");
    $("#tblMeisaiSPTable_BottomRight").css("height", xBottomHeight + "px");
    <%'左下領域スクロール連動部の幅'%>
    $("#divLinkageScrollVertical").css("height", xBottomHeight + "px");
    $("#tblMeisaiSPTable_BottomLeft").css("height", xBottomHeight + "px");
    <%'明細テーブル幅の調整 '%>
    var MARGIN_WIDTH = 58;
    var LEFT_WIDTH = 212;
    var OFFSET_BORDER = 300;
    var WIDTH_JugyoinKubunName = 32;
    var WIDTH_JugyoinCode = 62;
    var WIDTH_Nenshosha = 52;
    var WIDTH_KanriKubun = 177;
    var WIDTH_ShiftRank = 42;
    var WIDTH_Hyouka = 67;
    var WIDTH_CheckAll = 32;
    var DATACELL_WIDTH;
    var DATECELL_WIDTH;
    switch (apMeisaiSearchResult.intInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        DATACELL_WIDTH = 65;
        DATECELL_WIDTH = 54;
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        DATACELL_WIDTH = 150;
        DATECELL_WIDTH = 150;
        break;
    }
    var xMinHeaderMargin = 93;
    var xMeisaiLeftWidth = 305;
    if (apJugyoinColumnVisibility.visibleJugyoinKubun) {
        xMinHeaderMargin += WIDTH_JugyoinKubunName;
        xMeisaiLeftWidth += WIDTH_JugyoinKubunName;
    }
    if (apJugyoinColumnVisibility.visibleJugyoinCode) {
        xMinHeaderMargin += WIDTH_JugyoinCode;
        xMeisaiLeftWidth += WIDTH_JugyoinCode;
    }
    if (apJugyoinColumnVisibility.visibleNenshosha) {
        xMinHeaderMargin += WIDTH_Nenshosha;
        xMeisaiLeftWidth += WIDTH_Nenshosha;
    }
    if (apJugyoinColumnVisibility.visibleKanriKubun) {
        xMinHeaderMargin += WIDTH_KanriKubun;
        xMeisaiLeftWidth += WIDTH_KanriKubun;
    }
    if (apJugyoinColumnVisibility.visibleShiftRank) {
        xMinHeaderMargin += WIDTH_ShiftRank;
        xMeisaiLeftWidth += WIDTH_ShiftRank;
    }
    if (apJugyoinColumnVisibility.visibleHyouka) {
        xMinHeaderMargin += WIDTH_Hyouka;
        xMeisaiLeftWidth += WIDTH_Hyouka;
    }
    if (apMeisaiSearchResult.intInputMethod == <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>) {
        xMinHeaderMargin += WIDTH_CheckAll;
        xMeisaiLeftWidth += WIDTH_CheckAll;
    }
    var xRightWidth = (DATACELL_WIDTH * apMeisaiSearchResult.DAY_COUNT);
    var xLimitWidth = (document.documentElement.scrollWidth || document.body.scrollWidth) - xMeisaiLeftWidth - MARGIN_WIDTH;
    if (xLimitWidth < DATACELL_WIDTH) {
        xLimitWidth = DATACELL_WIDTH;
    }
    if (xRightWidth > xLimitWidth) {
        xRightWidth = xLimitWidth;
    }
    var xMeisaiWidth = xMinHeaderMargin + 530;
    if (xMeisaiWidth < 980) {
        xMeisaiWidth = 980;
    }
    <%'縦計折り畳みヘッダの左マージン・幅'%>
    $("#tblMeisaiMinimizeHeader").css("margin-left", xMinHeaderMargin + "px");
    $("#tblMeisaiMinimizeHeader").css("width", (LEFT_WIDTH + xRightWidth) + "px");
    <%'従業員ヘッダの幅'%>
    $("table.tblMeisaiLeft").css("width", xMeisaiLeftWidth + "px");
    <%'右側各セルの幅'%>
    $("td.cell_PatternMeisai").css("width", DATACELL_WIDTH + "px");
    $("td.cell_DataRight").css("width", DATACELL_WIDTH + "px");
    $("td.cell_Date").css("width", DATECELL_WIDTH + "px");
    <%'右下テーブルの幅'%>
    $("table.tblPatternData").css("width", (DATACELL_WIDTH * apMeisaiSearchResult.DAY_COUNT) + "px");
    <%'右下スクロール用divの幅'%>
    $("#divScroll").css("width", (xRightWidth + SCROLL_SIZE) + "px");
    <%'右上領域スクロール連動部の幅'%>
    $("#divLinkageScrollHorizontal").css("width", xRightWidth + "px");
    if (xMinHeaderMargin < 280) {
        xRightWidth += (280 - xMinHeaderMargin);
    }
    $("#cellMeisaiSPTable_TopRight").css("width", xRightWidth + "px");
}
<%
    Else
'************************************************************************
'*  JS関数名    : asResizeMeisai
'*  機能概要    : 明細のサイズ調整処理
'*  引数        : 無し
'*  備考        : タブレットの場合SuperTableを使わないので高さの制御はなし。
'*              : ・全項目表示ボタンの位置調整
'*              : ・総計情報・折り畳みヘッダの位置調整
'*              : ・データセルの幅調整
'*              : ・その他の画面崩れ対応の幅調整
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 24.8.20  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
function asResizeMeisai() {
    var PATTERN_HEIGHT = 22;
    var xRowCountVirticalSum;
    switch (apMeisaiSearchResult.intInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        xRowCountVirticalSum = apMeisaiSearchResult.PATTERN_COUNT + 1;
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        xRowCountVirticalSum = apMeisaiSearchResult.TIME_ZONE_COUNT;
        break;
    }
    if (apMeisaiSearchResult.blnShowRequiredNumber) {
        xRowCountVirticalSum += 1;
    }
    if (apMeisaiSearchResult.blnShowSumHour) {
        xRowCountVirticalSum += 1;
    }
    if (apMeisaiSearchResult.blnShowSumNumber) {
        xRowCountVirticalSum += 1;
        if (apMeisaiSearchResult.intExecKubun == <% = P_CON_EXEC_KUBUN_COPY %>) {
            xRowCountVirticalSum += 1;
        }
    }
    <%'全項目表示ボタンの位置調整'%>
    var xDisplayAllTop = 40;
    if (apMeisaiSearchResult.intExecKubun == <% = P_CON_EXEC_KUBUN_REFER %> || apMeisaiSearchResult.intExecKubun == <% = P_CON_EXEC_KUBUN_COPY %>) {
        xDisplayAllTop += 22;
    }
    if (apMeisaiSearchResult.intInputMethod == <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>) {
        xDisplayAllTop += 35;
    }
    if (apMeisaiSearchResult.blnShowTotalInfo) {
        xDisplayAllTop += 38;
    }
    if (apMeisaiSearchResult.blnShowDailySum) {
        var xVirticalSumHeight = xRowCountVirticalSum * PATTERN_HEIGHT;
        xDisplayAllTop += xVirticalSumHeight;
    }
    $("#imgDisplayAll").css("top", xDisplayAllTop + "px");
    
    var LEFT_WIDTH = 213;
    var WIDTH_JugyoinKubunName = 32;
    var WIDTH_JugyoinCode = 62;
    var WIDTH_Nenshosha = 52;
    var WIDTH_KanriKubun = 184;
    var WIDTH_ShiftRank = 42;
    var WIDTH_Hyouka = 80;
    var WIDTH_CheckAll = 32;
    var JUGYOIN_WIDTH = 218;
    var PATTERN_MEISAI_CELL_WIDTH;
    var DATACELL_WIDTH;
    var DATECELL_WIDTH;
    switch (apMeisaiSearchResult.intInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        PATTERN_MEISAI_CELL_WIDTH = 71;
        DATACELL_WIDTH = 90;
        DATECELL_WIDTH = 79;
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        PATTERN_MEISAI_CELL_WIDTH = 121;
        DATACELL_WIDTH = 150;
        DATECELL_WIDTH = 139;
        break;
    }
    var DATAJUGYOIN_WIDTH = 200;
    var xMinHeaderMargin = 93;
    var xMeisaiLeftWidth = 305;
    if (apJugyoinColumnVisibility.visibleJugyoinKubun) {
        xMinHeaderMargin += WIDTH_JugyoinKubunName;
        xMeisaiLeftWidth += WIDTH_JugyoinKubunName;
    }
    if (apJugyoinColumnVisibility.visibleJugyoinCode) {
        xMinHeaderMargin += WIDTH_JugyoinCode;
        xMeisaiLeftWidth += WIDTH_JugyoinCode;
    }
    if (apJugyoinColumnVisibility.visibleNenshosha) {
        xMinHeaderMargin += WIDTH_Nenshosha;
        xMeisaiLeftWidth += WIDTH_Nenshosha;
    }
    if (apJugyoinColumnVisibility.visibleKanriKubun) {
        xMinHeaderMargin += WIDTH_KanriKubun;
        xMeisaiLeftWidth += WIDTH_KanriKubun;
    }
    if (apJugyoinColumnVisibility.visibleShiftRank) {
        xMinHeaderMargin += WIDTH_ShiftRank;
        xMeisaiLeftWidth += WIDTH_ShiftRank;
    }
    if (apJugyoinColumnVisibility.visibleHyouka) {
        xMinHeaderMargin += WIDTH_Hyouka;
        xMeisaiLeftWidth += WIDTH_Hyouka;
    }
    if (apMeisaiSearchResult.intInputMethod == <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>) {
        xMinHeaderMargin += WIDTH_CheckAll;
        xMeisaiLeftWidth += WIDTH_CheckAll;
    }
    var xRightWidth = ((DATACELL_WIDTH + 2) * apMeisaiSearchResult.DAY_COUNT);
    <%'縦計折り畳みヘッダの左マージン・幅'%>
    $("#tblMeisaiMinimizeHeader").css("margin-left", xMinHeaderMargin + "px");
    $("#tblMeisaiMinimizeHeader").css("width", (LEFT_WIDTH + xRightWidth) + "px");
    <%'従業員ヘッダの幅'%>
    $("table.tblMeisaiLeft").css("width", xMeisaiLeftWidth + "px");
    <%'右側各セルの幅'%>
    $("td.cell_PatternMeisai").css("width", PATTERN_MEISAI_CELL_WIDTH + "px");
    $("td.cell_DataRight").css("width", DATACELL_WIDTH + "px");
    $("td.cell_Date").css("width", DATECELL_WIDTH + "px");
    <%'右側氏名の幅'%>
    $("td.cell_RightJugyoinName").css("width", DATAJUGYOIN_WIDTH + "px");
    <%'右側tableの幅'%>
    $("#tbodyPatternData").css("width", xRightWidth + "px");
    $("#tbodyDayHeader").css("width", (xRightWidth + JUGYOIN_WIDTH) + "px");
    $("#tbodyShiftPattenData").css("width", (xRightWidth + JUGYOIN_WIDTH) + "px");
    $("#tblMeisaiSPTable_TopRight").css("width", (xRightWidth + 1) + "px");
    $("#tblMeisaiSPTable_TopRight_Day").css("width", (xRightWidth + 1 + JUGYOIN_WIDTH) + "px");
    $("#tblMeisaiSPTable_BottomRight").css("width", (xRightWidth + 1 + JUGYOIN_WIDTH) + "px");
    <%'右側divの幅'%>
    $("#divLinkageScrollHorizontal").css("width", (xRightWidth + 7 + JUGYOIN_WIDTH) + "px");
    $("#divScroll").css("width", (xRightWidth + 7 + JUGYOIN_WIDTH) + "px");
}
<%
    End If
%>

<%'
'************************************************************************
'*  JS関数名    : asCreateOptions_ShiftType
'*  機能概要    : シフトパターンセレクトの作成処理
'*  引数        : vId      : セレクトのID
'*              : vIsLayer : レイヤ用の場合true
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.14  セレクトボックス消滅バグ対応 by 吉村
'************************************************************************
%>
function asCreateOptions_ShiftType(vId, vIsLayer) {
    <%
    'HTMLタグのイメージ'
    '<select id="intShiftPattern" class="right" style="width: 180px;">'
    '    <option value="1" selected>早番</option>'
    '    …'
    '    <option value="2">遅番</option>'
    '</select>'
    %>
    var $xSelect = $("#" + vId);
    $xSelect.prop("disabled", true);
    $xSelect.empty();
    if (vIsLayer) {
        var $xOption = $("<option>", {"value": 0, "text": "自由入力"});
        $xOption.prop("selected", "selected");
        $xSelect.append($xOption);
    }
    for (var xRow = 0; xRow < apMeisaiSearchResult.PATTERN_COUNT; xRow++) {
        var xPatternInfo = apMeisaiSearchResult.patternInfoList[xRow];
        if (!xPatternInfo.isSuppress) {
            var xWorkTime_F = afConvertWorkTimeMinute(xPatternInfo.workTime_F);
            var xWorkTime_T = afConvertWorkTimeMinute(xPatternInfo.workTime_T, true);
            if (vIsLayer || xWorkTime_F < xWorkTime_T) {
                var $xOption = $("<option>", {"value": xPatternInfo.patternCd, "text": xPatternInfo.patternName});
                if (!vIsLayer && xRow == 0) {
                    $xOption.prop("selected", "selected");
                }
                $xSelect.append($xOption);
            }
        }
    }
    if (!vIsLayer) {
        for (var xRow = 0; xRow < apMeisaiSearchKintaiKihon.WORK_KUBUN_CNT; xRow++) {
            var xWorkKubun = apMeisaiSearchKintaiKihon.workKubun[xRow];
            if (xWorkKubun.workKubunType == 1) {
                var $xOption = $("<option>", {"value": xWorkKubun.workKubun + 100000, "text": xWorkKubun.workKubunName});
                $xSelect.append($xOption);
            }
        }
        var $xOption = $("<option>", {"value": 999999, "text": "勤務設定(従業員マスタ)"});
        $xSelect.append($xOption);
    }
    $xSelect.prop("disabled", false);
}
<%'
'************************************************************************
'*  JS関数名    : asScrollTables
'*  機能概要    : 明細テーブルのスクロール処理
'*  引数        : 無し
'*  備考        : SuperTable
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asScrollTables() {
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    $("#divLinkageScrollHorizontal").scrollLeft($("#divScroll").scrollLeft());
    $("#divLinkageScrollVertical").scrollTop($("#divScroll").scrollTop());
    <% End If %>
}

<%'
'************************************************************************
'*  JS関数名    : asChangeEditableType
'*  機能概要    : 画面表示ラジオボタンの変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeEditableType() {
    asHideMessage();
    var xShowCheckbox = false;
    var xShowLink = false;
    switch ($("input[name=intEditableType]:checked").val()) {
    case "<%=P_CON_EDITABLE_TYPE_CHECK%>":
        xShowCheckbox = true;
        break;
    case "<%=P_CON_EDITABLE_TYPE_LINK%>":
        xShowLink = true;
        break;
    case "<%=P_CON_EDITABLE_TYPE_CHECK_LINK%>":
        xShowCheckbox = true;
        xShowLink = true;
        break;
    }
    $("#tblShiftType").toggle(xShowCheckbox);
    $("#tbodyShiftPattenHeader input.blnCheckAll").toggle(xShowCheckbox);
    $("#tbodyShiftPattenData input.blnDay").toggle(xShowCheckbox);
    $("#tbodyShiftPattenData span.lblShiftPatten").toggle(!xShowLink);
    $("#tbodyShiftPattenData span.linkShiftPatten").toggle(xShowLink);
    asResizeMeisai();
}
<%'
'************************************************************************
'*  JS関数名    : asChangePatternTable
'*  機能概要    : パターン表部の表示切替
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangePatternTable() {
    asTogglePatternTable($("#imgMinimizePattern").attr("src") !== "<% = G_CON_IMG_BTN_MINIMIZE_TB %>");
}
<%'
'************************************************************************
'*  JS関数名    : asTogglePatternTable
'*  機能概要    : パターン表部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asTogglePatternTable(vFlg) {
    $("table.tblPatternTable").toggle(vFlg);
    <%'画像を変更 '%>
    if (vFlg) {
        $("#imgMinimizePattern").attr("title","パターンを隠す")
                                .attr("alt","パターンを隠す")
                                .attr("src","<%=G_CON_IMG_BTN_MINIMIZE_TB%>");
    } else {
        $("#imgMinimizePattern").attr("title","パターンを表示する")
                                .attr("alt","パターンを表示する")
                                .attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_TB%>");
    }
    apMeisaiSearchResult.blnShowDailySum = vFlg;
    asResizeMeisai();
}
<%'
'************************************************************************
'*  JS関数名    : asShowAllColumn
'*  機能概要    : 従業員列の全項目表示処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asShowAllColumn() {
    var xColumnNameList = ["JugyoinKubun", "JugyoinCode", "Nenshosha", "KanriKubun", "ShiftRank", "Hyouka"];
    for (var xIdx = 0; xIdx < xColumnNameList.length; xIdx++) {
        var xKey = "visible" + xColumnNameList[xIdx];
        var xSelector = "td.cell_" + xColumnNameList[xIdx];
        if (apMeisaiSearchResult[xKey]) {
            $(xSelector).toggle(true);
            apJugyoinColumnVisibility[xKey] = true;
            csSaveCookie(xKey, "1");
        }
    }
    asResizeMeisai();
}
<%'
'************************************************************************
'*  JS関数名    : asToggleColumn
'*  機能概要    : 従業員列の項目を表示制御処理
'*  引数        : vColumnName : 項目に対応するキーワード
'*              : vSwitch     : 表示する場合true、非表示化の場合false
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asToggleColumn(vColumnName, vSwitch) {
    var xSelector = "td.cell_" + vColumnName;
    var xKey = "visible" + vColumnName;
    $(xSelector).toggle(vSwitch);
    apJugyoinColumnVisibility[xKey] = vSwitch;
    csSaveCookie(xKey, (vSwitch ? "1" : "0"));
    asResizeMeisai();
}

<%'
'************************************************************************
'*  JS関数名    : asChangeDayCheckbox
'*  機能概要    : 日付単位のチェックボックス変更処理
'*  引数        : vChecked : チェック状態
'*              : vRow     : 行INDEX(従業員と対応)
'*              : vCol     : 列INDEX(日付と対応)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asChangeDayCheckbox(vChecked, vRow, vCol) {
    asHideMessage();
    <%'明細反映情報の取得'%>
    var xSelectedInfo = afChangeCheckbox_GetSelectedInfo(vChecked);
    <%'従業員シフトデータ更新・HTML更新'%>
    asChangeCheckbox_Manipulate(xSelectedInfo, vRow, vCol);
    if (apMeisaiSearchResult.blnCalculateTiming) {
        <%'（１）労働時間再計算'%>
        asCalculateWorkTime(vRow);
    }
    <%'DBとの同期'%>
    asSyncDatabaseDay(vRow, vCol, xSelectedInfo.isMaster);
}
<%'
'************************************************************************
'*  JS関数名    : asChangeJugyoinCheckbox
'*  機能概要    : 従業員単位のチェックボックス変更処理
'*  引数        : vChecked : チェック状態
'*              : vRow     : 行INDEX(従業員と対応)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asChangeJugyoinCheckbox(vChecked, vRow) {
    asHideMessage();
    if (!vChecked || $("#tbodyShiftPattenData input.blnDay" + vRow + ":checked").size() > 0) {
        if (!confirm("設定が変更されますがよろしいですか？")) {
            $("#blnCheckAll_" + vRow).prop("checked", !vChecked);
            return;
        }
    }
    <%'明細反映情報の取得'%>
    var xSelectedInfo = afChangeCheckbox_GetSelectedInfo(vChecked);
    for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
        switch (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[xCol].settingKubun) {
        case <% = P_CON_SETTING_KUBUN_REFER %>:
        case <% = P_CON_SETTING_KUBUN_INPUT %>:
        case <% = P_CON_SETTING_KUBUN_MODIFIED %>:
            <%'従業員シフトデータ更新・HTML更新'%>
            $("#blnDay" + vRow + "_" + xCol).prop("checked", vChecked);
            asChangeCheckbox_Manipulate(xSelectedInfo, vRow, xCol);
            break;
        default:
            break;
        }
    }
    if (apMeisaiSearchResult.blnCalculateTiming) {
        <%'（１）労働時間再計算'%>
        asCalculateWorkTime(vRow);
    }
    <%'DBとの同期'%>
    asSyncDatabaseJugyoin(vRow, xSelectedInfo);
}
<%'
'************************************************************************
'*  JS関数名    : afChangeCheckbox_GetSelectedInfo
'*  機能概要    : チェックボックス変更処理のサブルーチン：明細反映情報の取得
'*  引数        : vChecked : チェック状態
'*  戻り値      : 明細反映情報
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afChangeCheckbox_GetSelectedInfo(vChecked) {
    var xIsMaster = false;
    var xWorkKubun = 0;
    var xPatternIdx = -1;
    var xShiftPatternCode = 0;
    var xShiftPatternAbbr = "<% = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY %>";
    if (vChecked) {
        var xVal = $("#intShiftPattern").val() - 0;
        if (xVal == 999999) {
            xIsMaster = true;
        } else {
            if (xVal < 100000) {
                xShiftPatternCode = xVal;
                for (var xIdx = 0; xIdx < apMeisaiSearchResult.PATTERN_COUNT; xIdx++) {
                    if (xShiftPatternCode == apMeisaiSearchResult.patternInfoList[xIdx].patternCd) {
                        xPatternIdx = xIdx;
                        xShiftPatternAbbr = apMeisaiSearchResult.patternInfoList[xIdx].patternAbbr;
                        break;
                    }
                }
            } else {
                xWorkKubun = xVal - 100000;
                if (xWorkKubun === <% = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY %>) {
                    xShiftPatternAbbr = "<% = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY %>";
                } else {
                    xShiftPatternAbbr = "<% = P_CON_WORK_SYMBOL_HOLIDAY %>";
                }
            }
        }
    } else {
        xWorkKubun = <% cwStr(P_CON_WORK_KUBUN_PUBLIC_HOLIDAY) %>;
    }
    return {isMaster : xIsMaster, workKubun : xWorkKubun, patternIdx: xPatternIdx, shiftPatternCode: xShiftPatternCode, shiftPatternAbbr: xShiftPatternAbbr};
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCheckbox_Manipulate
'*  機能概要    : チェックボックス変更処理のサブルーチン：従業員シフトデータ更新・HTML更新
'*  引数        : vSelectedInfo : 明細反映情報
'*              : vRow          : 行INDEX(従業員と対応)
'*              : vCol          : 列INDEX(日付と対応)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeCheckbox_Manipulate(vSelectedInfo, vRow, vCol) {
    <%'apMeisaiSearchResultの従業員シフトデータ更新'%>
    var xHtml;
    if (vSelectedInfo.isMaster) {
        var xWorkSetting = apMeisaiSearchResult.jugyoinDataList[vRow].workSetting[apMeisaiSearchResult.dateDataList[vCol].weekday];
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].patternCd = xWorkSetting.patternCd;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_F = xWorkSetting.workTime_F;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_T = xWorkSetting.workTime_T;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_F = xWorkSetting.restTime1_F;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_T = xWorkSetting.restTime1_T;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_F = xWorkSetting.restTime2_F;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_T = xWorkSetting.restTime2_T;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_F = xWorkSetting.restTime3_F;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_T = xWorkSetting.restTime3_T;
        if (xWorkSetting.workOrRest == 1) {
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workKubun = <% = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY %>;
            xHtml = "<% = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY %>";
        } else {
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workKubun = 0;
            xHtml = asGetWorkSymbolHtml(0, xWorkSetting.patternCd, xWorkSetting.workTime_F, xWorkSetting.workTime_T, vRow, vCol);
        }
    } else {
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workKubun = vSelectedInfo.workKubun;
        apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].patternCd = vSelectedInfo.shiftPatternCode;
        if (vSelectedInfo.patternIdx >= 0) {
            var xPatternInfo = apMeisaiSearchResult.patternInfoList[vSelectedInfo.patternIdx];
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_F = xPatternInfo.workTime_F;
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_T = xPatternInfo.workTime_T;
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_F = xPatternInfo.restTime1_F;
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_T = xPatternInfo.restTime1_T;
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_F = xPatternInfo.restTime2_F;
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_T = xPatternInfo.restTime2_T;
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_F = xPatternInfo.restTime3_F;
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_T = xPatternInfo.restTime3_T;
        } else {
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_F = "";
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_T = "";
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_F = "";
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_T = "";
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_F = "";
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_T = "";
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_F = "";
            apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_T = "";
        }
        xHtml = vSelectedInfo.shiftPatternAbbr;
    }
    <%'HTML更新'%>
    asChangeCheckbox_ManipulateHtml(xHtml, vRow, vCol);
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].settingKubun = <% = P_CON_SETTING_KUBUN_MODIFIED %>;
}

<%'
'************************************************************************
'*  JS関数名    : asGetWorkSymbolHtml
'*  機能概要    : 設定内容HTMLの取得処理
'*  引数        : vintWorkKubun : 勤務区分
'*              : vintPatternCd : パターンCD
'*              : vWorkTime_F   : 出勤時間
'*              : vWorkTime_T   : 退勤時間
'*              : vRow          : 行INDEX
'*              : vCol          : 列INDEX
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asGetWorkSymbolHtml(vintWorkKubun, vintPatternCd, vWorkTime_F, vWorkTime_T, vRow, vCol) {
    var xHtml;
    if (vWorkTime_F == "") {
        if (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].ouenData.length > 0) {
            xHtml = "<% = P_CON_WORK_SYMBOL_OUEN %>";
        } else {
            if (vintWorkKubun == <% = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY %>) {
                xHtml = "<% = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY %>";
            } else {
                xHtml = "<% = P_CON_WORK_SYMBOL_HOLIDAY %>";
            }
        }
    } else {
        switch (apMeisaiSearchResult.intInputMethod) {
        case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
            xHtml = vWorkTime_F.replace(":", "<br>");
            break;
        case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
            xHtml = "<% = P_CON_WORK_SYMBOL_FREELY_INPUT %>";
            break;
        }
        if (vintPatternCd > 0) {
            for (var xIdx = 0; xIdx < apMeisaiSearchResult.PATTERN_COUNT; xIdx++) {
                if (vintPatternCd == apMeisaiSearchResult.patternInfoList[xIdx].patternCd) {
                    if (vWorkTime_F == apMeisaiSearchResult.patternInfoList[xIdx].workTime_F &&
                        vWorkTime_T == apMeisaiSearchResult.patternInfoList[xIdx].workTime_T) {
                        xHtml = apMeisaiSearchResult.patternInfoList[xIdx].patternAbbr;
                    } else {
                        xHtml = "(" + apMeisaiSearchResult.patternInfoList[xIdx].patternAbbr + ")";
                    }
                    break;
                }
            }
        }
    }
    return xHtml;
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCheckbox_ManipulateHtml
'*  機能概要    : チェックボックス変更処理のサブルーチン：HTML更新
'*  引数        : vHtml : HTML
'*              : vRow  : 行INDEX(従業員と対応)
'*              : vCol  : 列INDEX(日付と対応)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function asChangeCheckbox_ManipulateHtml(vHtml, vRow, vCol) {
    $("#lblShiftPatten" + vRow + "_" + vCol).html(vHtml);
    $("#linkShiftPatten" + vRow + "_" + vCol).html(vHtml);
    if (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].settingKubun != <% = P_CON_SETTING_KUBUN_MODIFIED %>) {
        $("#cell_ShiftPattenData" + vRow + "_" + vCol).removeClass("<% = P_CON_SETTING_CLASS_REFER & " " & P_CON_SETTING_CLASS_INPUT %>").addClass("<% = P_CON_SETTING_CLASS_MODIFIED %>");
    }
}
<%'
'************************************************************************
'*  JS関数名    : asOnFocusInputTime
'*  機能概要    : 開始時刻・終了時刻でフォーカス取得時の処理
'*  引数        : vObj    : オブジェクト
'*              : vRow    : 行INDEX(従業員と対応)
'*              : vCol    : 列INDEX(日付と対応)
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function asOnFocusInputTime(vObj, vRow, vCol) {
    $("#strWorkTime_F_" + vRow + "_" + vCol + ", #strWorkTime_T_" + vRow + "_" + vCol
     + ", #strRestTime1_F_" + vRow + "_" + vCol + ", #strRestTime1_T_" + vRow + "_" + vCol
     + ", #strRestTime2_F_" + vRow + "_" + vCol + ", #strRestTime2_T_" + vRow + "_" + vCol
     + ", #strRestTime3_F_" + vRow + "_" + vCol + ", #strRestTime3_T_" + vRow + "_" + vCol).removeClass("hasError");
}
<%'
'************************************************************************
'*  JS関数名    : asOnBlurInputTime
'*  機能概要    : 開始時刻・終了時刻でフォーカスロスト時の処理
'*  引数        : vObj    : オブジェクト
'*              : vRow    : 行INDEX(従業員と対応)
'*              : vCol    : 列INDEX(日付と対応)
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function asOnBlurInputTime(vObj, vRow, vCol) {
    if (!afValidateInputTime(vObj, vRow, vCol, false)) {
        return;
    }
    var undef;
    var xWorkTime_F = $("#strWorkTime_F_" + vRow + "_" + vCol).val();
    var xWorkTime_T = $("#strWorkTime_T_" + vRow + "_" + vCol).val();
    var xRestTime1_F = $("#strRestTime1_F_" + vRow + "_" + vCol).val();
    var xRestTime1_T = $("#strRestTime1_T_" + vRow + "_" + vCol).val();
    var xRestTime2_F = $("#strRestTime2_F_" + vRow + "_" + vCol).val();
    var xRestTime2_T = $("#strRestTime2_T_" + vRow + "_" + vCol).val();
    var xRestTime3_F = $("#strRestTime3_F_" + vRow + "_" + vCol).val();
    var xRestTime3_T = $("#strRestTime3_T_" + vRow + "_" + vCol).val();
    if (xRestTime1_F === undef) {
        xRestTime1_F = "";
    }
    if (xRestTime1_T === undef) {
        xRestTime1_T = "";
    }
    if (xRestTime2_F === undef) {
        xRestTime2_F = "";
    }
    if (xRestTime2_T === undef) {
        xRestTime2_T = "";
    }
    if (xRestTime3_F === undef) {
        xRestTime3_F = "";
    }
    if (xRestTime3_T === undef) {
        xRestTime3_T = "";
    }
    if (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_F == xWorkTime_F && apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_T == xWorkTime_T) {
        if (apMeisaiSearchResult.intInputRestTime < 1 ||
            (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_F == xRestTime1_F && apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_T == xRestTime1_T)) {
            if (apMeisaiSearchResult.intInputRestTime < 2 ||
                (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_F == xRestTime2_F && apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_T == xRestTime2_T)) {
                if (apMeisaiSearchResult.intInputRestTime < 3 ||
                    (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_F == xRestTime3_F && apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_T == xRestTime3_T)) {
                    <%'変化なし'%>
                    return;
                }
            }
        }
    }
    var xintWorkKubun = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workKubun;
    var xintPatternCd = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].patternCd;
    var xHtml;
    if (xWorkTime_F != "" && xWorkTime_T != "") {
        if (afGetWorkKubunType(xintWorkKubun) == 1) {
            xintWorkKubun = 0;
        }
        xHtml = asGetWorkSymbolHtml(xintWorkKubun, xintPatternCd, xWorkTime_F, xWorkTime_T, vRow, vCol);
    } else {
        xintWorkKubun = <% cwStr(P_CON_WORK_KUBUN_PUBLIC_HOLIDAY) %>;
        xintPatternCd = 0;
        xHtml = "<% = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY %>";
    }
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workKubun = xintWorkKubun;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].patternCd = xintPatternCd;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_F = xWorkTime_F;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_T = xWorkTime_T;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_F = xRestTime1_F;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_T = xRestTime1_T;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_F = xRestTime2_F;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime2_T = xRestTime2_T;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_F = xRestTime3_F;
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime3_T = xRestTime3_T;
    asChangeCheckbox_ManipulateHtml(xHtml, vRow, vCol);
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].settingKubun = <% = P_CON_SETTING_KUBUN_MODIFIED %>;
    if (apMeisaiSearchResult.blnCalculateTiming) {
        <%'労働時間再計算'%>
        asCalculateWorkTime(vRow);
    }
    <%'DBとの同期'%>
    asSyncDatabaseDay(vRow, vCol, false);
}
<%'
'************************************************************************
'*  JS関数名    : afValidateInputTime
'*  機能概要    : 開始時刻・終了時刻でフォーカスロスト時のバリデート処理
'*  引数        : vObj    : オブジェクト
'*              : vRow    : 行INDEX(従業員と対応)
'*              : vCol    : 列INDEX(日付と対応)
'*              : vStrict : 厳密チェック(妥当性エラー以外でもフォーカスを戻す)時true
'*  戻り値      : 正常時true、エラー時false
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function afValidateInputTime(vObj, vRow, vCol, vStrict) {
    switch (apMeisaiSearchResult.intInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        if (afGetWorkKubunType(apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workKubun) == 1) {
            return true;
        }
        <%'24時間チェック'%>
        var xWorkTime_F = afConvertWorkTimeMinute(apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_F);
        var xWorkTime_T = afConvertWorkTimeMinute(apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_T, true);
        if (xWorkTime_F == null && xWorkTime_T == null) {
            break;
        }
        if (xWorkTime_F == 0 && xWorkTime_T == 1440 && apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].restTime1_F == "") {
            var xStop = false;
            if (vStrict) {
                xStop = !confirm("２４時間シフトはエラーデータとして更新されます。\n※時間：０、人件費：０");
            }
            if (xStop) {
                csFocus($("#blnDay" + vRow + "_" + vCol));
                return false;
            }
        }
        <%'範囲チェック'%>
        if (xWorkTime_F >= xWorkTime_T) {
            if (vStrict) {
                alert("時間設定は、シフト開始時間(" + apMeisaiSearchKintaiKihon.strShiftBeginTime + ")をまたがない範囲を入力してください。");
                csFocus($("#blnDay" + vRow + "_" + vCol));
            }
            return false;
        }
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        var $xWorkTime_F = $("#strWorkTime_F_" + vRow + "_" + vCol);
        var $xWorkTime_T = $("#strWorkTime_T_" + vRow + "_" + vCol);
        var $xRestTime1_F = $("#strRestTime1_F_" + vRow + "_" + vCol);
        var $xRestTime1_T = $("#strRestTime1_T_" + vRow + "_" + vCol);
        var $xRestTime2_F = $("#strRestTime2_F_" + vRow + "_" + vCol);
        var $xRestTime2_T = $("#strRestTime2_T_" + vRow + "_" + vCol);
        var $xRestTime3_F = $("#strRestTime3_F_" + vRow + "_" + vCol);
        var $xRestTime3_T = $("#strRestTime3_T_" + vRow + "_" + vCol);
        <%'時刻妥当性チェック＋丸め処理'%>
        if (vObj) {
            var $vObj = $(vObj);
            var xRoundTime;
            var xRoundFlg;
            
            if ($vObj.hasClass("workTime")) {
                if ($vObj.hasClass("timeFrom")) {
                    xRoundTime = apMeisaiSearchKintaiKihon.intWorkMarumeMinute;
                    xRoundFlg = 0;
                } else {
                    xRoundTime = apMeisaiSearchKintaiKihon.intLeaveMarumeMinute;
                    xRoundFlg = 1;
                }
            } else {
                xRoundTime = apMeisaiSearchKintaiKihon.intRestMarumeMinute;
                xRoundFlg = ($vObj.hasClass("timeFrom") ? 1 : 0);
            }
            if (!cfValidateIsTime2_jQueryObj($vObj, xRoundTime, xRoundFlg)) {
                $vObj.addClass("hasError");
                return false;
            }
        } else {
            if (!cfValidateIsTime2_jQueryObj($xWorkTime_F, apMeisaiSearchKintaiKihon.intWorkMarumeMinute, 0)) {
                $xWorkTime_F.addClass("hasError");
                return false;
            }
            if (!cfValidateIsTime2_jQueryObj($xWorkTime_T, apMeisaiSearchKintaiKihon.intLeaveMarumeMinute, 1)) {
                $xWorkTime_T.addClass("hasError");
                return false;
            }
            if ($xRestTime1_F.length) {
                if (!cfValidateIsTime2_jQueryObj($xRestTime1_F, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 1)) {
                    $xRestTime1_F.addClass("hasError");
                    return false;
                }
                if (!cfValidateIsTime2_jQueryObj($xRestTime1_T, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 0)) {
                    $xRestTime1_T.addClass("hasError");
                    return false;
                }
            }
            if ($xRestTime2_F.length) {
                if (!cfValidateIsTime2_jQueryObj($xRestTime2_F, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 1)) {
                    $xRestTime2_F.addClass("hasError");
                    return false;
                }
                if (!cfValidateIsTime2_jQueryObj($xRestTime2_T, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 0)) {
                    $xRestTime2_T.addClass("hasError");
                    return false;
                }
            }
            if ($xRestTime3_F.length) {
                if (!cfValidateIsTime2_jQueryObj($xRestTime3_F, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 1)) {
                    $xRestTime3_F.addClass("hasError");
                    return false;
                }
                if (!cfValidateIsTime2_jQueryObj($xRestTime3_T, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 0)) {
                    $xRestTime3_T.addClass("hasError");
                    return false;
                }
            }
        }
        <%'相関必須チェック'%>
        if ($xWorkTime_F.val() != "") {
            if ($xWorkTime_T.val() != "") {
                //OK
            } else {
                $xWorkTime_T.addClass("hasError");
                if (vStrict) {
                    alert("時間を入力してください");
                    csFocus($xWorkTime_T);
                }
                return false;
            }
        } else {
            if ($xWorkTime_T.val() != "") {
                $xWorkTime_F.addClass("hasError");
                if (vStrict) {
                    alert("時間を入力してください");
                    csFocus($xWorkTime_F);
                }
                return false;
            } else {
                if (($xRestTime1_F.val() || "") != "" || ($xRestTime1_T.val() || "") != "" ||
                    ($xRestTime2_F.val() || "") != "" || ($xRestTime2_T.val() || "") != "" ||
                    ($xRestTime3_F.val() || "") != "" || ($xRestTime3_T.val() || "") != "") {
                    $xWorkTime_F.addClass("hasError");
                    if (vStrict) {
                        alert("時間を入力してください");
                        csFocus($xWorkTime_F);
                    }
                    return false;
                } else {
                    return true;
                }
            }
        }
        <%'相関チェック'%>
        var xOuenDataList = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].ouenData;
        if (!afValidateTime_CorrelationCheck($xWorkTime_F, $xWorkTime_T, $xRestTime1_F, $xRestTime1_T, $xRestTime2_F, $xRestTime2_T, $xRestTime3_F, $xRestTime3_T, xOuenDataList, vStrict)) {
            return false;
        }
        break;
    }
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : asMoveInputTimeFocus
'*  機能概要    : 開始時刻・終了時刻でエンター押下時のフォーカス移動処理
'*  引数        : vType   : 0:出勤時刻・退勤時刻、1:休憩1、2:休憩2、3:休憩3
'*              : vIsFrom : Fromの場合true
'*              : vRow    : 行INDEX(従業員と対応)
'*              : vCol    : 列INDEX(日付と対応)
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function asMoveInputTimeFocus(vType, vIsFrom, vRow, vCol) {
    if (vIsFrom) {
        if (vType === 0) {
            csFocus($("#strWorkTime_T_" + vRow + "_" + vCol));
        } else {
            csFocus($("#strRestTime" + vType + "_T_" + vRow + "_" + vCol));
        }
    } else {
        var xType = vType;
        var xRow = vRow;
        var xCol = vCol;
        switch ($("input[name=intInputDirection]:checked").val()) {
        case "<% cwStr(P_CON_INPUT_DIRECTION_VERTICAL) %>":
            if (vRow < (apMeisaiSearchResult.JUGYOIN_COUNT - 1) || xType < apMeisaiSearchResult.intInputRestTime) {
                if (xType < apMeisaiSearchResult.intInputRestTime) {
                    xType++;
                } else {
                    xType = 0;
                    xRow++;
                }
            } else {
                if (vCol < (apMeisaiSearchResult.DAY_COUNT - 1)) {
                    xType = 0;
                    xRow = 0;
                    xCol++;
                } else {
                    xType = 0;
                    xRow = 0;
                    xCol = 0;
                }
            }
            break;
        case "<% cwStr(P_CON_INPUT_DIRECTION_HORIZONTAL) %>":
            if (vCol < (apMeisaiSearchResult.DAY_COUNT - 1) || xType < apMeisaiSearchResult.intInputRestTime) {
                if (xType < apMeisaiSearchResult.intInputRestTime) {
                    xType++;
                } else {
                    xType = 0;
                    xCol++;
                }
            } else {
                if (vRow < (apMeisaiSearchResult.JUGYOIN_COUNT - 1)) {
                    xType = 0;
                    xRow++;
                    xCol = 0;
                } else {
                    xType = 0;
                    xRow = 0;
                    xCol = 0;
                }
            }
            break;
        }
        var $xNextArea;
        if (xType === 0) {
            $xNextArea = $("#idTextWorkTime_" + xRow + "_" + xCol);
        } else {
            $xNextArea = $("#idTextRestTime" + xType + "_" + xRow + "_" + xCol);
        }
        if ($xNextArea.size() > 0 && $xNextArea.css("display") != "none") {
            if (xType === 0) {
                csFocus($("#strWorkTime_F_" + xRow + "_" + xCol));
            } else {
                csFocus($("#strRestTime" + xType + "_F_" + xRow + "_" + xCol));
            }
        } else {
            asMoveInputTimeFocus(xType, vIsFrom, xRow, xCol);
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReflectAllApply
'*  機能概要    : 申請（休暇）一括反映処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function asReflectAllApply() {
    var xRowList = [];
    for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            if (apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].applyKubun == <% = P_CON_APPLY_KUBUN_REST %>) {
                if (apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workKubun != apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.workKubun) {
                    <%'休暇申請を反映'%>
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workKubun = apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.workKubun;
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].patternCd = 0;
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workTime_F = "";
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workTime_T = "";
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime1_F = "";
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime1_T = "";
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime2_F = "";
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime2_T = "";
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime3_F = "";
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime3_T = "";
                    <%'HTML更新'%>
                    switch (apMeisaiSearchResult.intInputMethod) {
                    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
                        $("#blnDay" + xRow + "_" + xCol).prop("checked", false);
                        break;
                    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
                        $("#strWorkTime_F_" + xRow + "_" + xCol
                        + ", #strWorkTime_T_" + xRow + "_" + xCol
                        + ", #strRestTime1_F_" + xRow + "_" + xCol
                        + ", #strRestTime1_T_" + xRow + "_" + xCol
                        + ", #strRestTime2_F_" + xRow + "_" + xCol
                        + ", #strRestTime2_T_" + xRow + "_" + xCol
                        + ", #strRestTime3_F_" + xRow + "_" + xCol
                        + ", #strRestTime3_T_" + xRow + "_" + xCol).val("");
                        if (apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.workKubun != <% = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY %>) {
                            $("#idTextWorkTime_" + xRow + "_" + xCol
                            + ", #idTextRestTime1_" + xRow + "_" + xCol
                            + ", #idTextRestTime2_" + xRow + "_" + xCol
                            + ", #idTextRestTime3_" + xRow + "_" + xCol
                            + ", #lblRestSymbol1_" + xRow + "_" + xCol
                            + ", #lblRestSymbol2_" + xRow + "_" + xCol
                            + ", #lblRestSymbol3_" + xRow + "_" + xCol).hide();
                            $("#lblWorkTime_" + xRow + "_" + xCol
                            + ", #lblRestTime1_" + xRow + "_" + xCol
                            + ", #lblRestTime2_" + xRow + "_" + xCol
                            + ", #lblRestTime3_" + xRow + "_" + xCol).text("").removeClass("hasError");
                        }
                        break;
                    }
                    var xHtml;
                    if (apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.workKubun == <% = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY %>) {
                        xHtml = "<% = P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY %>";
                    } else {
                        xHtml = "<% = P_CON_WORK_SYMBOL_HOLIDAY %>";
                    }
                    asChangeCheckbox_ManipulateHtml(xHtml, xRow, xCol);
                    apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].settingKubun = <% = P_CON_SETTING_KUBUN_MODIFIED %>;
                    xRowList.push(xRow);
                }
            }
        }
    }
    _.uniq(xRowList, true);
    if (apMeisaiSearchResult.blnCalculateTiming) {
        <%'（１）労働時間再計算'%>
        for (var xIdx = 0; xIdx < xRowList.length; xIdx++) {
            <%'労働時間の再計算'%>
            asCalculateWorkTime(xRowList[xIdx]);
        }
    }
    
    <%'休暇申請をDB反映'%>
    asSyncDatabaseRestApply();
}

<%'
'************************************************************************
'*  JS関数名    : asPdf_ter220_1
'*  機能概要    : 期間シフト表の出力処理(ajax+ポップアップ)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asPdf_ter220_1() {
    for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            if (!afValidateInputTime(null, xRow, xCol, true)) {
                return;
            }
        }
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
         strLogName         : "<% = apstrLogName %>"
        ,strWorkCreateDate  : apMeisaiSearchResult.strWorkCreateDate
        ,targetKikanFrom    : apMeisaiSearchResult.dateTargetKikanFrom
        ,targetKikanTo      : apMeisaiSearchResult.dateTargetKikanTo
        ,intTargetKikanDays : apMeisaiSearchResult.DAY_COUNT
        ,lngKigyo           : apMeisaiSearchResult.lngKigyo
        ,intTenpoCd         : apMeisaiSearchResult.intTenpoCd
        ,strLastUpdateDate  : apMeisaiSearchResult.strLastUpdateDate
        ,intFcMode          : apMeisaiSearchResult.intFcMode
        ,strShiftBeginTime  : apKintaiKihon.strShiftBeginTime
    };
    asDebugShowMap(xDataMap, "asPdf_ter220_1")
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    $.ajax({
        url: "../tef210/pdf_ter220_1_ajax.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text);
            try {
                var xResult = $.parseJSON(text);
                if (xResult.strMessage === "") {
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tef210/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
                    xUrl = xUrl + "&hidPdfType=ter220_1";
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=yes";
                    window.open(xUrl, "", xOption)
                } else {
                    <%' エラーメッセージ表示 '%>
                    asShowMessage(xResult.strMessage);
                    asToggleDivKensaku(false);
                }
            } catch (e) {
                asShowMessage("<%= MSG_ERR001%>");
                asToggleDivKensaku(false);
                asConsoleLog(e);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<%= MSG_ERR001%>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asPdf_tef050_1
'*  機能概要    : シフト申請一覧の出力処理(ajax+ポップアップ)
'*  引数        : 無し
'*  備考        : サーバ側処理は、tef050に委譲
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asPdf_tef050_1() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' Ajax実行 '%>
    <%'パラメータ取得 '%>
    var xConvertKensakuJouken = function (vKubun) {
        if (vKubun == <% = P_CON_KIKAN_KUBUN_GATSUDO %>) {
            return 2;
        } else {
            return 1;
        }
    };
    var xConvertShainKubun = function (vKubun) {
        switch (vKubun) {
        case <% = P_CON_JUGYOIN_KUBUN_SHAIN %>:
            return 1;
        case <% = P_CON_JUGYOIN_KUBUN_PA %>:
            return 2;
        case <% = P_CON_JUGYOIN_KUBUN_ALL %>:
            return 3;
        }
    };
    var xDataMap = {
         strLogName         : "<% = apstrLogName %>"
        ,hidKensakuJouken   : xConvertKensakuJouken(apMeisaiSearchResult.intKikanKubun)
        ,hidSelDateGatsudo  : apMeisaiSearchResult.dateTargetGatsudo.substr(0,7)
        ,hidSelDateFrom     : apMeisaiSearchResult.dateTargetKikanFrom
        ,hidSelDateTo       : apMeisaiSearchResult.dateTargetKikanTo
        ,hidJugyouinKubun   : xConvertShainKubun(apMeisaiSearchResult.intJugyoinKubun)
        ,hidShainCode       : apMeisaiSearchResult.strJugyoinCd
        ,hidSelKigyoCode    : apMeisaiSearchResult.lngKigyo
        ,hidKensakuTenpoCode: apMeisaiSearchResult.intTenpoCd
        ,hidselBusho        : apMeisaiSearchResult.intBusho
        ,hidFcMode          : apMeisaiSearchResult.intFcMode
        ,hidKitenDay        : apMeisaiSearchResult.strKitenDay
    };
    asDebugShowMap(xDataMap, "asPdf_tef050_1")
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    $.ajax({
        url: "../tef050/create_preview_ajax.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text);
            try {
                var xResult = $.parseJSON(text);
                if (xResult.strMessage === "") {
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tef210/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
                    xUrl = xUrl + "&hidPdfType=tef050_1";
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=yes";
                    window.open(xUrl, "", xOption)
                } else {
                    <%' エラーメッセージ表示 '%>
                    asShowMessage(xResult.strMessage);
                    asToggleDivKensaku(false);
                }
            } catch (e) {
                asShowMessage("<%= MSG_ERR001%>");
                asToggleDivKensaku(false);
                asConsoleLog(e);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<%= MSG_ERR001%>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asMovePageTEF060
'*  機能概要    : 画面遷移処理(TEF060)
'*  引数        : vType      : 1(日付リンク押下時)、2(氏名リンク押下時)
'*              : vDate      : 日付(yyyy/MM/dd)
'*              : vJugyoinCd : 社員CD
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
var apJugyoinKubunMapTEF060 = {
     <% cwStr(P_CON_JUGYOIN_KUBUN_SHAIN) %> : 0
    ,<% cwStr(P_CON_JUGYOIN_KUBUN_PA)    %> : 1
    ,<% cwStr(P_CON_JUGYOIN_KUBUN_ALL)   %> : 2
};
var apAgeKubunMapTEF060 = {
     <% cwStr(P_CON_AGE_KUBUN_UNDER_18)    %> : 1
    ,<% cwStr(P_CON_AGE_KUBUN_18_OR_OLDER) %> : 2
    ,<% cwStr(P_CON_AGE_KUBUN_ALL)         %> : 3
};
var apSortOrderMapTEF060 = {
     <% cwStr(P_CON_SORT_ORDER_PATTERN) %> : 0
    ,<% cwStr(P_CON_SORT_ORDER_INPUT)   %> : 1
    ,<% cwStr(P_CON_SORT_ORDER_BUSHO)   %> : 2
};
function asMovePageTEF060(vType, vDate, vJugyoinCd) {
    if (apModifyMeisaiFlag) {
        if (!confirm(MSG_COMF010)) {
            return;
        }
    }
    frmMovePageTEF060.radKensakuJyouken.value = vType;
    switch (vType) {
    case 1:
        frmMovePageTEF060.hidselDate.value    = vDate;
        frmMovePageTEF060.intTargetDays.value = 1;
        frmMovePageTEF060.txtSyainCd.value    = apMeisaiSearchResult.strJugyoinCd;
        break;
    case 2:
        frmMovePageTEF060.hidselDate.value    = apMeisaiSearchResult.dateTargetKikanFrom;
        frmMovePageTEF060.intTargetDays.value = apMeisaiSearchResult.DAY_COUNT;
        frmMovePageTEF060.txtSyainCd.value    = vJugyoinCd;
        break;
    }
    frmMovePageTEF060.selKigyo.value        = apMeisaiSearchResult.lngKigyo;
    frmMovePageTEF060.selTenpo.value        = apMeisaiSearchResult.intTenpo;
    frmMovePageTEF060.selBusyo.value        = apMeisaiSearchResult.intBusho;
    frmMovePageTEF060.intJugyoinKubun.value = apJugyoinKubunMapTEF060[apMeisaiSearchResult.intJugyoinKubun];
    frmMovePageTEF060.intAgeKubun.value     = apAgeKubunMapTEF060[apMeisaiSearchResult.intAgeKubun];
    frmMovePageTEF060.intKanrikubun1.value  = apMeisaiSearchResult.intKanrikubun1;
    frmMovePageTEF060.intKanrikubun2.value  = apMeisaiSearchResult.intKanrikubun2;
    frmMovePageTEF060.intKanrikubun3.value  = apMeisaiSearchResult.intKanrikubun3;
    frmMovePageTEF060.hidSort.value         = apSortOrderMapTEF060[apMeisaiSearchResult.intSortOrder];
    frmMovePageTEF060.hidBackInfo.value     = apMeisaiSearchResult.hidBackInfo;
    frmMovePageTEF060.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（開始）
'*  引数        : vName : ボタンのname属性
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asUpdate_Meisai(vName) {
    asHideMessage();
    for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            if (!afValidateInputTime(null, xRow, xCol, true)) {
                return;
            }
        }
    }
    if (!confirm(MSG_COMF003)) {
        return;
    }
    <%'コマンドボタンを非表示'%>
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdUpdateAndShow]").hide();
    if (vName === "imgCmdUpdate") {
        <%'明細部を非表示'%>
        $("#divMeisai").hide();
    }
    <%'ajaxWait画像を表示'%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%'同期状況の検証'%>
    var xValidateLimit = (new Date()).getTime() + <%= P_CON_AJAX_TIMEOUT%>;
    asUpdate_Meisai_Validate(vName, xValidateLimit, false);
}
<%
'************************************************************************
'*  JS関数名    : asUpdate_Meisai_Validate
'*  機能概要    : 明細更新処理（同期状況の検証・この処理を通過後、実際の更新処理発行）
'*  引数        : vName          : ボタンのname属性
'*              : vValidateLimit : 待ち合わせ限界Time値
'*              : vRetryDone     : リトライ発行済みの場合true
'*  備考        : apSyncStatusTableの構造について。
'*              : 初期状態は、{1:{},2:{},3:{}}。
'*              : 日付指定、従業員指定、休暇申請一括反映がそれぞれ上記のキーと対応し、
'*              : 値のオブジェクトにまた、以下のオブジェクトが格納される。
'*              : キー：以下のいずれかの形式
'*              :     ・(行INDEX)_(列INDEX)_(ミリ秒) (※1:日指定)
'*              :     ・(行INDEX)_(ミリ秒)           (※2:従業員指定)
'*              :     ・(ミリ秒)                     (※3:休暇申請一括反映)
'*              : 値：以下のオブジェクト
'*              :     ・キー:isFinished、       値:(終了済みの場合true)
'*              :     ・キー:row、              値:(行INDEX)
'*              :     ・キー:col、              値:(列INDEX)
'*              :     ・キー:msec、             値:(ミリ秒)
'*              :     ・キー:strLastUpdateDate、値:(前回更新日時)
'*              :     ・キー:retryKey、         値:(リトライの場合前回のキー)
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asUpdate_Meisai_Validate(vName, vValidateLimit, vRetryDone) {
    asConsoleLog("asUpdate_Meisai_Validate('" + vName + "', " + vValidateLimit + ", " + vRetryDone + ")");
    var xRetryDone = vRetryDone;
    var xResult = true;
    var xMsec = (new Date()).getTime();
    if (vRetryDone) {
        for (var xKey in apSyncStatusTable[<% = P_CON_SYNC_TYPE_DAY %>]) {
            xResult = false;
            var xSyncStatus = apSyncStatusTable[xKey];
            if (xSyncStatus && xSyncStatus.retryKey && xSyncStatus.isFinished) {
                <%'リトライエラー'%>
                asShowMessage("<%= MSG_ERR001%>");
                asConsoleLog("リトライエラー");
                asConsoleLog(apSyncStatusTable);
                <%'検索条件入力部非表示化・明細部非表示化・ajaxWait非表示化'%>
                asToggleDivKensaku(false);
                $("#divMeisai").hide();
                afAjaxWaitHide();
                return;
            }
        }
    } else {
        var xRetryTargetTable = {};
        var xRetryFlag = false;
        for (var xKey in apSyncStatusTable[<% = P_CON_SYNC_TYPE_REST_APPLY %>]) {
            asConsoleLog("apSyncStatusTable[<% = P_CON_SYNC_TYPE_REST_APPLY %>] in (" + xKey + ")");
            var xSyncStatus = apSyncStatusTable[xKey];
            if (xSyncStatus && xSyncStatus.strLastUpdateDate == apMeisaiSearchResult.strLastUpdateDate) {
                xResult = false;
                if (xMsec - xSyncStatus.msec > <% = P_CON_UPDATE_SYNC_INTERVAL %>) {
                    <%'リトライ対象を探す'%>
                    for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
                        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
                            if (apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].applyKubun == <% = P_CON_APPLY_KUBUN_REST %>) {
                                xRetryTargetTable[xRow + "_" + xCol] = {row:xRow,col:xCol};
                            }
                        }
                    }
                    xRetryFlag = true;
                    break;
                }
            }
        }
        if (xResult || xRetryFlag) {
            for (var xKey in apSyncStatusTable[<% = P_CON_SYNC_TYPE_JYUGYOIN %>]) {
                asConsoleLog("apSyncStatusTable[<% = P_CON_SYNC_TYPE_JYUGYOIN %>] in (" + xKey + ")");
                var xSyncStatus = apSyncStatusTable[xKey];
                if (xSyncStatus) {
                    if (xSyncStatus.strLastUpdateDate == apMeisaiSearchResult.strLastUpdateDate) {
                        xResult = false;
                        if (xMsec - xSyncStatus.msec > <% = P_CON_UPDATE_SYNC_INTERVAL %>) {
                            <%'行単位リトライ対象'%>
                            for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
                                switch (apMeisaiSearchResult.jugyoinDataList[xSyncStatus.row].shiftData[xCol].settingKubun) {
                                case <% = P_CON_SETTING_KUBUN_REFER %>:
                                case <% = P_CON_SETTING_KUBUN_INPUT %>:
                                case <% = P_CON_SETTING_KUBUN_MODIFIED %>:
                                    xRetryTargetTable[xSyncStatus.row + "_" + xCol] = {row:xSyncStatus.row,col:xCol};
                                    break;
                                default:
                                    break;
                                }
                            }
                            xRetryFlag = true;
                        } else {
                            xRetryFlag = false;
                            break;
                        }
                    }
                } else {
                    xResult = false;
                    xRetryFlag = false;
                    break;
                }
            }
        }
        if (xResult || xRetryFlag) {
            for (var xKey in apSyncStatusTable[<% = P_CON_SYNC_TYPE_DAY %>]) {
                asConsoleLog("apSyncStatusTable[<% = P_CON_SYNC_TYPE_DAY %>] in (" + xKey + ")");
                var xSyncStatus = apSyncStatusTable[xKey];
                if (xSyncStatus) {
                    if (xSyncStatus.strLastUpdateDate == apMeisaiSearchResult.strLastUpdateDate) {
                        xResult = false;
                        if (xMsec - xSyncStatus.msec > <% = P_CON_UPDATE_SYNC_INTERVAL %>) {
                            <%'リトライ対象'%>
                            xRetryTargetTable[xSyncStatus.row + "_" + xSyncStatus.col] = {row:xSyncStatus.row,col:xSyncStatus.col};
                            xRetryFlag = true;
                        } else {
                            xRetryFlag = false;
                            break;
                        }
                    }
                } else {
                    xResult = false;
                    xRetryFlag = false;
                    break;
                }
            }
        }
        if (xRetryFlag) {
            <%'同期状態管理テーブル初期化'%>
            apSyncStatusTable = {<% = P_CON_SYNC_TYPE_DAY %>:{},<% = P_CON_SYNC_TYPE_JYUGYOIN %>:{},<% = P_CON_SYNC_TYPE_REST_APPLY %>:{}};
            for (var xKey in xRetryTargetTable) {
                <%'リトライの同期処理発行'%>
                asSyncDatabaseDay(xRetryTargetTable[xKey].row, xRetryTargetTable[xKey].col);
            }
            xRetryDone = true;
        }
    }
    if (xResult) {
        <%'更新Ajax処理の発行'%>
        asUpdate_Meisai_Exec(vName);
    } else {
        if (xMsec < vValidateLimit) {
            <%'完了待ち合わせ'%>
            setTimeout(function(){asUpdate_Meisai_Validate(vName, vValidateLimit, xRetryDone);}, <% = P_CON_UPDATE_SYNC_INTERVAL %>);
        } else {
            <%'タイムアウト'%>
            asShowMessage("<%= MSG_ERR001%>");
            asConsoleLog("同期待ち合わせがタイムアウト");
            asConsoleLog(apSyncStatusTable);
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai_Exec
'*  機能概要    : 明細更新処理（更新Ajax処理の発行)
'*  引数        : vName : ボタンのname属性
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*  更新履歴    : Rev 15.9.03  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asUpdate_Meisai_Exec(vName) {
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = {
         strLogName         : "<% = apstrLogName %>"
        ,strWorkCreateDate  : apMeisaiSearchResult.strWorkCreateDate
        ,targetKikanFrom    : apMeisaiSearchResult.dateTargetKikanFrom
        ,targetKikanTo      : apMeisaiSearchResult.dateTargetKikanTo
        ,lngKigyo           : apMeisaiSearchResult.lngKigyo
        ,intTenpoCd         : apMeisaiSearchResult.intTenpoCd
        ,intBusho           : apMeisaiSearchResult.intBusho
        ,strLastUpdateDate  : apMeisaiSearchResult.strLastUpdateDate
        ,intFcMode          : apMeisaiSearchResult.intFcMode
        ,strButtonName      : vName
    };
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_Meisai_Exec");
    asConsoleLog("Ajax実行");
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    $.ajax({
        url: "../tef210/meisai_ajax_update.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text);
            try {
                var xResult = $.parseJSON(text);
                asShowMessage(xResult.strResultMessage);
                apMeisaiSearchResult.strLastUpdateDate = xResult.strUpdateDate;
                if (vName === "imgCmdUpdateAndShow") {
                    for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
                        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
                            var xsettingKubun = apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].settingKubun
                            if (xsettingKubun != <% = P_CON_SETTING_KUBUN_DISABLED %> && xsettingKubun != <% = P_CON_SETTING_KUBUN_OUEN %>) {
                                $("#cell_ShiftPattenData" + xRow + "_" + xCol).removeClass("<% = P_CON_SETTING_CLASS_MODIFIED %>").addClass("<% = P_CON_SETTING_CLASS_INPUT %>");
                            apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].settingKubun = <% = P_CON_SETTING_KUBUN_INPUT %>;
                        }
                    }
                }
                if (xResult.intResultCode_TotalInfo === <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                        <%	If (apintTimeDisp = P_CON_TIMEDISP_10) Then%>
                            $("#idTotalWorkTime").text(xResult.strTotalWorkTime);
                        <%	Else%>
                            $("#idTotalWorkTime").text(afConvertDecimalToSexagesimal(xResult.strTotalWorkTime));
                        <%	End If%>
                        $("#idTotalShiftJinkenHi").text(xResult.strTotalShiftJinkenHi);
                        $("#idRateOfShiftJinkenHi").text(xResult.strRateOfShiftJinkenHi);
                    }
                    $("img[name=imgCmdUpdate]").show();
                    $("img[name=imgCmdUpdateAndShow]").show();
                }
            } catch (e) {
                asShowMessage("<%= MSG_ERR001%>");
                asConsoleLog(e);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<%= MSG_ERR001%>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            apModifyMeisaiFlag = false;
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}
<%'

'******
'*----- レイヤ系関数
'******


'************************************************************************
'*  JS関数名    : asOpenPopupShiftOfDayLayer
'*  機能概要    : シフト時間設定レイヤ表示
'*  引数        : vRow : 行INDEX
'*              : vCol : 列INDEX
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
var apShiftOfDay = {};
var apPatternCd = 0;
var apRequireConfirm = false;
function asOpenPopupShiftOfDayLayer(vRow, vCol) {
    asHideMessage();
    <%' シフト時間設定レイヤを非表示 '%>
    $("#idShiftOfDayLayer").hide();
    <%' Wait画像を表示 '%>
    afAjaxWaitShow();
    <%'シフトパターンセレクトの作成'%>
    if ($("#intShiftPattern_ShiftOfDay>option").length == 0) {
        asCreateOptions_ShiftType("intShiftPattern_ShiftOfDay", true);
    }
    <%'勤務区分セレクトの作成'%>
    if ($("#intWorkKubun_ShiftOfDay>option").length == 0) {
        asCreateOptions_WorkKubun("intWorkKubun_ShiftOfDay");
    }
    <%'レイヤーにデータセット'%>
    var xMoment = moment(apMeisaiSearchResult.dateTargetKikanFrom, "YYYY/MM/DD");
    xMoment.add(vCol, "days");
    $("#idDateText_ShiftOfDay").text(xMoment.format("YYYY/MM/DD（ddd）"));
    $("#idShainName_ShiftOfDay").text(apMeisaiSearchResult.jugyoinDataList[vRow].shainName);
    apShiftOfDay.Row = vRow;
    apShiftOfDay.Col = vCol;
    apPatternCd = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].patternCd;
    apRequireConfirm = (apPatternCd > 0 || apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workTime_F !== "");
    asInitialize_ShiftOfDay(false);
    
    <%'レイヤーを表示'%>
    afShowLayer("idShiftOfDayLayer");
    <%'Wait画面非表示化 '%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_ShiftOfDay
'*  機能概要    : 表示初期化処理（シフト時間設定レイヤ）
'*  引数        : vResetFlg : リセットフラグ
'*              : vInitializeFlg : 初期表示の情報に戻す場合true
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asInitialize_ShiftOfDay(vResetFlg, vInitializeFlg) {
    var xShiftData_ShiftOfDay = apMeisaiSearchResult.jugyoinDataList[apShiftOfDay.Row].shiftData[apShiftOfDay.Col];
    if (!vResetFlg) {
        <%'初期表示情報エリアの設定'%>
        var xWorkKubunName = "";
        if (xShiftData_ShiftOfDay.isOuen) {
            xWorkKubunName = xShiftData_ShiftOfDay.workKubunName;
        } else {
            for (var xRow = 0; xRow < apMeisaiSearchKintaiKihon.WORK_KUBUN_CNT; xRow++) {
                if (apMeisaiSearchKintaiKihon.workKubun[xRow].workKubun == xShiftData_ShiftOfDay.registed.workKubun) {
                    xWorkKubunName = apMeisaiSearchKintaiKihon.workKubun[xRow].workKubunName;
                    break;
                }
            }
        }
        $("#idRegisteredWorkKubun_ShiftOfDay").text(xWorkKubunName);
        var xShiftPatternName = "";
        for (var xRow = 0; xRow < apMeisaiSearchResult.PATTERN_COUNT; xRow++) {
            if (apMeisaiSearchResult.patternInfoList[xRow].patternCd == xShiftData_ShiftOfDay.registed.patternCd) {
                xShiftPatternName = apMeisaiSearchResult.patternInfoList[xRow].patternName;
                break;
            }
        }
        $("#idRegisteredShiftPattern_ShiftOfDay").text(xShiftPatternName);
        var xWorkTime = "";
        if (xShiftData_ShiftOfDay.registed.workTime_F != "" && xShiftData_ShiftOfDay.registed.workTime_T) {
            xWorkTime = xShiftData_ShiftOfDay.registed.workTime_F + " ～ " + xShiftData_ShiftOfDay.registed.workTime_T;
        }
        $("#idRegisteredWorkTime_ShiftOfDay").text(xWorkTime);
        var xRestTime = [];
        if (xShiftData_ShiftOfDay.registed.restTime1_F != "" && xShiftData_ShiftOfDay.registed.restTime1_T) {
            xRestTime.push(xShiftData_ShiftOfDay.registed.restTime1_F + " ～ " + xShiftData_ShiftOfDay.registed.restTime1_T);
        }
        if (xShiftData_ShiftOfDay.registed.restTime2_F != "" && xShiftData_ShiftOfDay.registed.restTime2_T) {
            xRestTime.push(xShiftData_ShiftOfDay.registed.restTime2_F + " ～ " + xShiftData_ShiftOfDay.registed.restTime2_T);
        }
        if (xShiftData_ShiftOfDay.registed.restTime3_F != "" && xShiftData_ShiftOfDay.registed.restTime3_T) {
            xRestTime.push(xShiftData_ShiftOfDay.registed.restTime3_F + " ～ " + xShiftData_ShiftOfDay.registed.restTime3_T);
        }
        $("#idRegisteredRestTime_ShiftOfDay").html(xRestTime.join("<br>"));
        <%'初期表示情報エリアの応援シフト'%>
        if (xShiftData_ShiftOfDay.ouenData.length == 0) {
            $("#idRegisteredOuenRow_ShiftOfDay").hide();
        } else {
            $("#idRegisteredOuenRow_ShiftOfDay").show();
            $("#idRegisteredOuenArea_ShiftOfDay").empty();
            $("#idRegisteredOuenArea_ShiftOfDay").append(afCreateOuenHTML(xShiftData_ShiftOfDay.ouenData));
        }
        <%'申請情報エリアの設定'%>
        if (xShiftData_ShiftOfDay.apply.count == 0) {
            $("#tblApply_ShiftOfDay").hide();
        } else {
            $("#tblApply_ShiftOfDay").show();
            var xWorkKubunName = "";
            var xWorkTime = "";
            if (xShiftData_ShiftOfDay.apply.delegateFlg) {
                xWorkKubunName = "<% = P_CON_APPLY_TEXT_DELEGATED %>";
            } else {
                for (var xRow = 0; xRow < apMeisaiSearchKintaiKihon.WORK_KUBUN_CNT; xRow++) {
                    if (apMeisaiSearchKintaiKihon.workKubun[xRow].workKubun == xShiftData_ShiftOfDay.apply.workKubun) {
                        xWorkKubunName = apMeisaiSearchKintaiKihon.workKubun[xRow].workKubunName;
                        break;
                    }
                }
                if (xShiftData_ShiftOfDay.apply.workTime_F != "" && xShiftData_ShiftOfDay.apply.workTime_T) {
                    xWorkTime = xShiftData_ShiftOfDay.apply.workTime_F + " ～ " + xShiftData_ShiftOfDay.apply.workTime_T;
                }
            }
            $("#idApplyWorkKubun_ShiftOfDay").text(xWorkKubunName);
            $("#idApplyWorkTime_ShiftOfDay").text(xWorkTime);
        }
        <%'入力部エリアの初回処理'%>
        $("#idShiftOfDayLayer").css("width", "800px");
        $("#idShiftOfDayLayerMeisai img.img_button").show();
        $("#idShiftOfDayLayerMeisai td.tdInputArea_ShiftOfDay").show();
        $("#idShiftOfDayLayerMeisai input, #idShiftOfDayLayerMeisai select").prop("disabled", false);
        if (xShiftData_ShiftOfDay.settingKubun == <% = P_CON_SETTING_KUBUN_OUEN %>) {
            $("#intWorkKubun_ShiftOfDay").hide();
            $("#lblWorkKubun_ShiftOfDay").text(xWorkKubunName);
        } else {
            $("#intWorkKubun_ShiftOfDay").show();
            $("#lblWorkKubun_ShiftOfDay").empty();
        }
    }
    <%'入力部エリアの設定'%>
    var xInitializeData;
    if (vInitializeFlg) {
        xInitializeData = xShiftData_ShiftOfDay.registed;
    } else {
        xInitializeData = xShiftData_ShiftOfDay;
    }
    $("#intWorkKubun_ShiftOfDay").val(xInitializeData.workKubun);
    $("#intShiftPattern_ShiftOfDay").val(xInitializeData.patternCd);
    if (xInitializeData.patternCd > 0 && xInitializeData.workTime_F == "") {
        for (var xIdx = 0; xIdx < apMeisaiSearchResult.PATTERN_COUNT; xIdx++) {
            if (xInitializeData.patternCd == apMeisaiSearchResult.patternInfoList[xIdx].patternCd) {
                var xPatternInfo = apMeisaiSearchResult.patternInfoList[xIdx];
                $("#strWorkTime_F_ShiftOfDay").val(xPatternInfo.workTime_F);
                $("#strWorkTime_T_ShiftOfDay").val(xPatternInfo.workTime_T);
                $("#strRestTime1_F_ShiftOfDay").val(xPatternInfo.restTime1_F);
                $("#strRestTime1_T_ShiftOfDay").val(xPatternInfo.restTime1_T);
                $("#strRestTime2_F_ShiftOfDay").val(xPatternInfo.restTime2_F);
                $("#strRestTime2_T_ShiftOfDay").val(xPatternInfo.restTime2_T);
                $("#strRestTime3_F_ShiftOfDay").val(xPatternInfo.restTime3_F);
                $("#strRestTime3_T_ShiftOfDay").val(xPatternInfo.restTime3_T);
                break;
            }
        }
    } else {
        $("#strWorkTime_F_ShiftOfDay").val(xInitializeData.workTime_F);
        $("#strWorkTime_T_ShiftOfDay").val(xInitializeData.workTime_T);
        $("#strRestTime1_F_ShiftOfDay").val(xInitializeData.restTime1_F);
        $("#strRestTime1_T_ShiftOfDay").val(xInitializeData.restTime1_T);
        $("#strRestTime2_F_ShiftOfDay").val(xInitializeData.restTime2_F);
        $("#strRestTime2_T_ShiftOfDay").val(xInitializeData.restTime2_T);
        $("#strRestTime3_F_ShiftOfDay").val(xInitializeData.restTime3_F);
        $("#strRestTime3_T_ShiftOfDay").val(xInitializeData.restTime3_T);
    }
    if (!vInitializeFlg && apMeisaiSearchResult.intInputMethod == <% = P_CON_INPUT_METHOD_TIME_HHMM %>) {
        var xMeisaiWorkTime_F = $("#strWorkTime_F_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val();
        var xMeisaiWorkTime_T = $("#strWorkTime_T_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val();
        if (xMeisaiWorkTime_F != "" ^ xMeisaiWorkTime_T != "") {
            if (afGetWorkKubunType(xInitializeData.workKubun) == 1) {
                $("#intWorkKubun_ShiftOfDay").val(0);
            }
            $("#intShiftPattern_ShiftOfDay").val(0);
        }
        $("#strWorkTime_F_ShiftOfDay").val(xMeisaiWorkTime_F);
        $("#strWorkTime_T_ShiftOfDay").val(xMeisaiWorkTime_T);
    }
    asChangeWorkKubun_ShiftOfDay();
    if (!vResetFlg) {
        asConsoleLog(xShiftData_ShiftOfDay);
        if (xShiftData_ShiftOfDay.settingKubun == <% = P_CON_SETTING_KUBUN_DISABLED %> || xShiftData_ShiftOfDay.isOuen) {
            <%'退職者or応援の場合編集不可'%>
            $("#idShiftOfDayLayer").css("width", "400px");
            $("#idShiftOfDayLayerMeisai img.img_button").hide();
            $("#idShiftOfDayLayerMeisai td.tdInputArea_ShiftOfDay").hide();
            $("#idShiftOfDayLayerMeisai input, #idShiftOfDayLayerMeisai select").prop("disabled", true);
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : afGetWorkKubunType
'*  機能概要    : 勤務区分種別取得処理
'*  引数        : vintWorkKubun : 勤務区分
'*  戻り値      : 勤務区分種別
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afGetWorkKubunType(vintWorkKubun) {
    var xWorkKubunType = 0;
    for (var xRow = 0; xRow < apMeisaiSearchKintaiKihon.WORK_KUBUN_CNT; xRow++) {
        if (apMeisaiSearchKintaiKihon.workKubun[xRow].workKubun == vintWorkKubun) {
            xWorkKubunType = apMeisaiSearchKintaiKihon.workKubun[xRow].workKubunType;
            break;
        }
    }
    return xWorkKubunType;
}
<%'
'************************************************************************
'*  JS関数名    : afCreateOuenHTML
'*  機能概要    : 応援情報HTML生成処理
'*  引数        : vOuenDataList : 応援シフトデータリスト
'*  戻り値      : 応援情報HTML
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afCreateOuenHTML(vOuenDataList) {
    var LENGTH = vOuenDataList.length;
    var xTenpoCd = -1;
    var xBushoCd = -1;
    var xHtml = "";
    var xIdx = 0;
    xHtml = xHtml + "";
    xHtml = xHtml + "<table style='width: 100%; margin: 0px;'>";
    
    while (xIdx < LENGTH) {
        var vOuenData = vOuenDataList[xIdx];
        xTenpoCd = vOuenData.tenpoCode;
        xBushoCd = vOuenData.bushoCode;
        xHtml = xHtml + "<tr>";
        xHtml = xHtml + "<td class='cell_header'>店舗名</td>";
        xHtml = xHtml + "<td class='cell_field'>" + vOuenData.tenpoName + "</td>";
        xHtml = xHtml + "</tr>";
        xHtml = xHtml + "<tr>";
        xHtml = xHtml + "<td class='cell_header'>部署名</td>";
        xHtml = xHtml + "<td class='cell_field'>" + vOuenData.bushoName + "</td>";
        xHtml = xHtml + "</tr>";
        xHtml = xHtml + "<tr>";
        var xWorkTimeList = [];
        xWorkTimeList.push(vOuenData.workTime_F + " ～ " + vOuenData.workTime_T);
        while (xIdx + 1 < LENGTH && xTenpoCd == vOuenDataList[xIdx + 1].tenpoCode && xBushoCd == vOuenDataList[xIdx + 1].bushoCode) {
            xIdx++;
            vOuenData = vOuenDataList[xIdx];
            xWorkTimeList.push(vOuenData.workTime_F + " ～ " + vOuenData.workTime_T);
        }
        xHtml = xHtml + "<td class='cell_field' colspan='2'>" + xWorkTimeList.join("<br>") + "</td>";
        xHtml = xHtml + "</tr>";
        xIdx++;
    }
    xHtml = xHtml + "</table>";
    return xHtml;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeWorkKubun_ShiftOfDay
'*  機能概要    : 勤務区分セレクト変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function asChangeWorkKubun_ShiftOfDay() {
    var xintWorkKubun = $("#intWorkKubun_ShiftOfDay").val();
    var xWorkKubunType = afGetWorkKubunType(xintWorkKubun);
    $("#intShiftPattern_ShiftOfDay").prop("disabled", (xWorkKubunType == 1));
    $("#idShiftOfDayLayerMeisai input.txtNum5").prop("disabled", (xWorkKubunType == 1));
}

<%'
'************************************************************************
'*  JS関数名    : asChangeShiftPattern_ShiftOfDay
'*  機能概要    : シフトパターンセレクト変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asChangeShiftPattern_ShiftOfDay() {
    if (apRequireConfirm) {
        if (confirm("ｼﾌﾄﾊﾟﾀｰﾝが変更されますがよろしいですか？")) {
            apRequireConfirm = false;
        } else {
            $("#intShiftPattern_ShiftOfDay").val(apPatternCd);
            return;
        }
    }
    var xintPatternCd = $("#intShiftPattern_ShiftOfDay").val();
    if (xintPatternCd > 0) {
        for (var xIdx = 0; xIdx < apMeisaiSearchResult.PATTERN_COUNT; xIdx++) {
            if (xintPatternCd == apMeisaiSearchResult.patternInfoList[xIdx].patternCd) {
                var xPatternInfo = apMeisaiSearchResult.patternInfoList[xIdx];
                $("#strWorkTime_F_ShiftOfDay").val(xPatternInfo.workTime_F);
                $("#strWorkTime_T_ShiftOfDay").val(xPatternInfo.workTime_T);
                $("#strRestTime1_F_ShiftOfDay").val(xPatternInfo.restTime1_F);
                $("#strRestTime1_T_ShiftOfDay").val(xPatternInfo.restTime1_T);
                $("#strRestTime2_F_ShiftOfDay").val(xPatternInfo.restTime2_F);
                $("#strRestTime2_T_ShiftOfDay").val(xPatternInfo.restTime2_T);
                $("#strRestTime3_F_ShiftOfDay").val(xPatternInfo.restTime3_F);
                $("#strRestTime3_T_ShiftOfDay").val(xPatternInfo.restTime3_T);
                break;
            }
        }
    }
    apPatternCd = xintPatternCd;
}

<%'
'************************************************************************
'*  JS関数名    : asRoundWorkTime_ShiftOfDay
'*  機能概要    : シフト時間・シフト休憩時間の変更時処理（入力チェックと丸め処理実施）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応・既存バグ対応 by 吉村
'************************************************************************
%>
function asRoundWorkTime_ShiftOfDay(vObj) {
    switch (vObj.id) {
    case "strWorkTime_F_ShiftOfDay":
        cfValidateIsTime2(vObj, apMeisaiSearchKintaiKihon.intWorkMarumeMinute, 0);
        break;
    case "strWorkTime_T_ShiftOfDay":
        cfValidateIsTime2(vObj, apMeisaiSearchKintaiKihon.intLeaveMarumeMinute, 1);
        break;
    case "strRestTime1_F_ShiftOfDay":
    case "strRestTime2_F_ShiftOfDay":
    case "strRestTime3_F_ShiftOfDay":
        cfValidateIsTime2(vObj, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 1);
        break;
    case "strRestTime1_T_ShiftOfDay":
    case "strRestTime2_T_ShiftOfDay":
    case "strRestTime3_T_ShiftOfDay":
        cfValidateIsTime2(vObj, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 0);
        break;
    }
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_ShiftOfDay
'*  機能概要    : 入力シフト時間設定を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_ShiftOfDay() {
    var xOuenDataList = apMeisaiSearchResult.jugyoinDataList[apShiftOfDay.Row].shiftData[apShiftOfDay.Col].ouenData;
    var OUEN_LENGTH = xOuenDataList.length;
    if ($("#intShiftPattern_ShiftOfDay").prop("disabled")) {
        if (OUEN_LENGTH == 0) {
            return true;
        } else {
            <%'応援データがある場合、休暇はＮＧ'%>
            alert("応援データがある場合、勤務区分に休暇は指定できません。");
            csFocus($("#intWorkKubun_ShiftOfDay"));
            return false;
        }
    }
    var $xWorkTime_F = $("#strWorkTime_F_ShiftOfDay");
    var $xWorkTime_T = $("#strWorkTime_T_ShiftOfDay");
    var $xRestTime1_F = $("#strRestTime1_F_ShiftOfDay");
    var $xRestTime1_T = $("#strRestTime1_T_ShiftOfDay");
    var $xRestTime2_F = $("#strRestTime2_F_ShiftOfDay");
    var $xRestTime2_T = $("#strRestTime2_T_ShiftOfDay");
    var $xRestTime3_F = $("#strRestTime3_F_ShiftOfDay");
    var $xRestTime3_T = $("#strRestTime3_T_ShiftOfDay");
    if (OUEN_LENGTH > 0) {
        if ($xWorkTime_F.val() == "" && $xWorkTime_T.val() == ""
         && $xRestTime1_F.val() == "" && $xRestTime1_T.val() == ""
         && $xRestTime2_F.val() == "" && $xRestTime2_T.val() == ""
         && $xRestTime3_F.val() == "" && $xRestTime3_T.val() == "") {
            <%'応援データがある場合、全部空を許容'%>
            return true;
        }
    }
    <%'シフト時間(開始時刻)：必須チェック・時刻妥当性チェック '%>
    if (!cfValidateIsBlank_jQueryObj($xWorkTime_F, "シフト時間(開始時刻)")) {
        return false;
    }
    if (!cfValidateIsTime2_jQueryObj($xWorkTime_F, apMeisaiSearchKintaiKihon.intWorkMarumeMinute, 0)) {
        return false;
    }
    <%'シフト時間(終了時刻)：必須チェック・時刻妥当性チェック '%>
    if (!cfValidateIsBlank_jQueryObj($xWorkTime_T, "シフト時間(終了時刻)")) {
        return false;
    }
    if (!cfValidateIsTime2_jQueryObj($xWorkTime_T, apMeisaiSearchKintaiKihon.intLeaveMarumeMinute, 1)) {
        return false;
    }
    <%'相関チェック'%>
    if (!afValidateTime_CorrelationCheck($xWorkTime_F, $xWorkTime_T, $xRestTime1_F, $xRestTime1_T, $xRestTime2_F, $xRestTime2_T, $xRestTime3_F, $xRestTime3_T, xOuenDataList, true)) {
        return false;
    }
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : afValidateTime_CorrelationCheck
'*  機能概要    : バリデート処理サブルーチン（出勤・退勤・休憩の相関チェック）
'*  引数        : $xWorkTime_F  : 出勤時刻テキストフィールドのjQueryオブジェクト
'*              : $xWorkTime_T  : 退勤時刻テキストフィールドのjQueryオブジェクト
'*              : $xRestTime1_F : 休憩１開始時刻テキストフィールドのjQueryオブジェクト
'*              : $xRestTime1_T : 休憩１終了時刻テキストフィールドのjQueryオブジェクト
'*              : $xRestTime2_F : 休憩１開始時刻テキストフィールドのjQueryオブジェクト
'*              : $xRestTime2_T : 休憩１終了時刻テキストフィールドのjQueryオブジェクト
'*              : $xRestTime3_F : 休憩１開始時刻テキストフィールドのjQueryオブジェクト
'*              : $xRestTime3_T : 休憩１終了時刻テキストフィールドのjQueryオブジェクト
'*              : vOuenDataList : 応援シフトデータリスト
'*              : vStrict       : 厳密チェック(妥当性エラー以外でもフォーカスを戻す)時true
'*  戻り値      : 正常時true、エラー時false
'*  備考        : 実施するチェック処理は以下の通り
'*              : ・２４時間シフトチェック（※エラーデータ扱いと通知）
'*              : ・シフト開始時間またぎチェック
'*              : ・休憩１開始/終了の相関必須チェック・時刻妥当性チェック
'*              : ・休憩１の範囲チェック
'*              : ・休憩２の入力順チェック
'*              : ・休憩２開始/終了の相関必須チェック・時刻妥当性チェック
'*              : ・休憩２の範囲チェック
'*              : ・休憩２の順序チェック
'*              : ・休憩２の重複チェック
'*              : ・休憩３の入力順チェック
'*              : ・休憩３開始/終了の相関必須チェック・時刻妥当性チェック
'*              : ・休憩３の範囲チェック
'*              : ・休憩３の順序チェック
'*              : ・休憩３の重複チェック
'*              : ・応援時間と出退勤時刻の境界チェック
'*              : ・応援時間と休憩時間の境界チェック
'*              : ・休憩回数チェック
'*  更新履歴    : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function afValidateTime_CorrelationCheck($xWorkTime_F, $xWorkTime_T, $xRestTime1_F, $xRestTime1_T, $xRestTime2_F, $xRestTime2_T, $xRestTime3_F, $xRestTime3_T, vOuenDataList, vStrict) {
    <%
    '・２４時間シフトチェック
    '  例）シフト開始時間を04:00として、04:00～28:00のシフトはエラーデータとして扱うため確認ダイアログを表示する
    %>
    var xWorkTime_F = afConvertWorkTimeMinute($xWorkTime_F.val());
    var xWorkTime_T = afConvertWorkTimeMinute($xWorkTime_T.val(), true);
    var xValue_RestTime1_F = $xRestTime1_F.val() || "";
    var xValue_RestTime1_T = $xRestTime1_T.val() || "";
    var xValue_RestTime2_F = $xRestTime2_F.val() || "";
    var xValue_RestTime2_T = $xRestTime2_T.val() || "";
    var xValue_RestTime3_F = $xRestTime3_F.val() || "";
    var xValue_RestTime3_T = $xRestTime3_T.val() || "";
    if (xWorkTime_F == 0 && xWorkTime_T == 1440 && 
        xValue_RestTime1_F == "" && xValue_RestTime1_T == "" &&
        xValue_RestTime2_F == "" && xValue_RestTime2_T == "" &&
        xValue_RestTime3_F == "" && xValue_RestTime3_T == "") {
        if (vStrict) {
            if (!confirm("２４時間シフトはエラーデータとして更新されます。\n※時間：０、人件費：０")) {
                csFocus($xWorkTime_F);
                return false;
            }
        } else {
            //csConsoleLog("２４時間シフトはエラーデータとして更新されます。\n※時間：０、人件費：０", $xWorkTime_F.attr("id"));
            $xWorkTime_F.addClass("hasError");
            $xWorkTime_T.addClass("hasError");
        }
        return true;
    }
    <%
    '・シフト開始時間またぎチェック
    '  例）シフト開始時間を04:00として、23:00～06:00のシフトはＮＧ（04:00～06:00＆23:00～04:00(28:00)に分割すると通る）
    %>
    if (xWorkTime_F >= xWorkTime_T) {
        if (vStrict) {
            alert("時間設定は、シフト開始時間(" + apMeisaiSearchKintaiKihon.strShiftBeginTime + ")をまたがない範囲を入力してください。");
            csFocus($xWorkTime_F);
        } else {
            //csConsoleLog("時間設定は、シフト開始時間(" + apMeisaiSearchKintaiKihon.strShiftBeginTime + ")をまたがない範囲を入力してください。", $xWorkTime_F.attr("id"));
            $xWorkTime_F.addClass("hasError");
            $xWorkTime_T.addClass("hasError");
        }
        return false;
    }
    var xRestTimeList = [];
    var xRestTime1_F = afConvertWorkTimeMinute(xValue_RestTime1_F);
    var xRestTime1_T = afConvertWorkTimeMinute(xValue_RestTime1_T);
    var xRestTime2_F = afConvertWorkTimeMinute(xValue_RestTime2_F);
    var xRestTime2_T = afConvertWorkTimeMinute(xValue_RestTime2_T);
    var xRestTime3_F = afConvertWorkTimeMinute(xValue_RestTime3_F);
    var xRestTime3_T = afConvertWorkTimeMinute(xValue_RestTime3_T);
    if (xRestTime1_F != null || xRestTime1_T != null) {
        <%'・休憩１(開始時刻)：必須チェック '%>
        if (vStrict) {
            if (!cfValidateIsBlank_jQueryObj($xRestTime1_F, "シフト休憩時間1(開始時刻)")) {
                return false;
            }
        } else {
            if (xRestTime1_F == null) {
                //csConsoleLog("シフト休憩時間1(開始時刻)を入力してください。", $xRestTime1_F.attr("id"));
                $xRestTime1_F.addClass("hasError");
                return false;
            }
        }
        <%'・休憩１(開始時刻)：時刻妥当性チェック '%>
        if (!cfValidateIsTime2_jQueryObj($xRestTime1_F, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 0)) {
            return false;
        }
        <%'・休憩１(終了時刻)：必須チェック '%>
        if (vStrict) {
            if (!cfValidateIsBlank_jQueryObj($xRestTime1_T, "シフト休憩時間1(終了時刻)")) {
                return false;
            }
        } else {
            if (xRestTime1_T == null) {
                //csConsoleLog("シフト休憩時間1(終了時刻)を入力してください。", $xRestTime1_T.attr("id"));
                $xRestTime1_T.addClass("hasError");
                return false;
            }
        }
        <%'・休憩１(終了時刻)：時刻妥当性チェック '%>
        if (!cfValidateIsTime2_jQueryObj($xRestTime1_T, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 1)) {
            return false;
        }
        <%
        '・休憩１：範囲チェック
        '  例）シフト開始時間を04:00として・・・
        '  例１）08:00出勤～20:00退勤、15:00～12:00の休憩のシフトはＮＧ（休憩１開始時刻≧休憩１終了時刻）
        '  例２）08:00出勤～20:00退勤、07:00～12:00の休憩のシフトはＮＧ（休憩１開始時刻≦出勤時刻）
        '  例３）08:00出勤～20:00退勤、18:00～20:30の休憩のシフトはＮＧ（退勤時刻≦休憩１終了時刻）
        %>
        if (xRestTime1_F >= xRestTime1_T || xRestTime1_F <= xWorkTime_F || xWorkTime_T <= xRestTime1_T) {
            if (vStrict) {
                alert("休憩時間は出退勤時間外の入力はできません。\r\n(※「出勤=休憩開始」「退勤=休憩終了」は無効です)");
                csFocus($xRestTime1_F);
            } else {
                //csConsoleLog("休憩時間は出退勤時間外の入力はできません。(※「出勤=休憩開始」「退勤=休憩終了」は無効です)", $xRestTime1_F.attr("id"));
                $xRestTime1_F.addClass("hasError");
                $xRestTime1_T.addClass("hasError");
            }
            return false;
        }
        xRestTimeList.push({time_F:xRestTime1_F, time_T:xRestTime1_T, obj_F:$xRestTime1_F, obj_T:$xRestTime1_T});
    }
    if (xRestTime2_F != null || xRestTime2_T != null) {
        <%
        '・休憩２の入力順チェック
        '  ※休憩１未入力で休憩２入力はＮＧ
        %>
        if (xRestTime1_F == null) {
            if (vStrict) {
                alert("休憩時間の入力順が不正です。");
                csFocus($xRestTime1_F);
            } else {
                //csConsoleLog("休憩時間の入力順が不正です。", $xRestTime2_F.attr("id"));
                $xRestTime1_F.addClass("hasError");
                $xRestTime1_T.addClass("hasError");
            }
            return false;
        }
        <%'・休憩２(開始時刻)：必須チェック '%>
        if (vStrict) {
            if (!cfValidateIsBlank_jQueryObj($xRestTime2_F, "シフト休憩時間2(開始時刻)")) {
                return false;
            }
        } else {
            if (xRestTime2_F == null) {
                //csConsoleLog("シフト休憩時間2(開始時刻)を入力してください。", $xRestTime2_F.attr("id"));
                $xRestTime2_F.addClass("hasError");
                return false;
            }
        }
        <%'・休憩２(開始時刻)：時刻妥当性チェック '%>
        if (!cfValidateIsTime2_jQueryObj($xRestTime2_F, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 0)) {
            return false;
        }
        <%'・休憩２(終了時刻)：必須チェック '%>
        if (vStrict) {
            if (!cfValidateIsBlank_jQueryObj($xRestTime2_T, "シフト休憩時間2(終了時刻)")) {
                return false;
            }
        } else {
            if (xRestTime2_T == null) {
                //csConsoleLog("シフト休憩時間2(終了時刻)を入力してください。", $xRestTime2_T.attr("id"));
                $xRestTime2_T.addClass("hasError");
                return false;
            }
        }
        <%'・休憩２(終了時刻)：時刻妥当性チェック '%>
        if (!cfValidateIsTime2_jQueryObj($xRestTime2_T, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 1)) {
            return false;
        }
        <%
        '・休憩２：範囲チェック
        '  例）シフト開始時間を04:00として・・・
        '  例１）08:00出勤～20:00退勤、15:00～12:00の休憩のシフトはＮＧ（休憩２開始時刻≧休憩２終了時刻）
        '  例２）08:00出勤～20:00退勤、07:00～12:00の休憩のシフトはＮＧ（休憩２開始時刻≦出勤時刻）
        '  例３）08:00出勤～20:00退勤、18:00～20:30の休憩のシフトはＮＧ（退勤時刻≦休憩２終了時刻）
        %>
        if (xRestTime2_F >= xRestTime2_T || xRestTime2_F <= xWorkTime_F || xWorkTime_T <= xRestTime2_T) {
            if (vStrict) {
                alert("休憩時間は出退勤時間外の入力はできません。\r\n(※「出勤=休憩開始」「退勤=休憩終了」は無効です)");
                csFocus($xRestTime2_F);
            } else {
                //csConsoleLog("休憩時間は出退勤時間外の入力はできません。(※「出勤=休憩開始」「退勤=休憩終了」は無効です)", $xRestTime2_F.attr("id"));
                $xRestTime2_F.addClass("hasError");
                $xRestTime2_T.addClass("hasError");
            }
            return false;
        }
        <%
        '・休憩２：順序チェック
        '  例）シフト開始時間を04:00として・・・08:00出勤～20:00退勤、17:00～18:00休憩１、12:00～13:00休憩２の休憩のシフトはＮＧ（休憩１＜休憩２にすると通る）
        %>
        if (xRestTime2_F < xRestTime1_F) {
            if (vStrict) {
                alert("休憩時間の入力順が不正です。");
                csFocus($xRestTime2_F);
            } else {
                //csConsoleLog("休憩時間の入力順が不正です。", $xRestTime2_F.attr("id"));
                $xRestTime2_F.addClass("hasError");
                $xRestTime2_T.addClass("hasError");
            }
            return false;
        } else {
            <%
            '・休憩２：重複チェック
            '  例）シフト開始時間を04:00として・・・08:00出勤～20:00退勤、12:00～15:00休憩１、15:00～18:00休憩２の休憩のシフトはＮＧ（休憩１と休憩２の間が必要）
            %>
            if (xRestTime2_F <= xRestTime1_T) {
                if (vStrict) {
                    alert("重複する時間は入力できません。");
                    csFocus($xRestTime2_F);
                } else {
                    //csConsoleLog("重複する時間は入力できません。", $xRestTime2_F.attr("id"));
                    $xRestTime2_F.addClass("hasError");
                    $xRestTime2_T.addClass("hasError");
                }
                return false;
            }
        }
        xRestTimeList.push({time_F:xRestTime2_F, time_T:xRestTime2_T, obj_F:$xRestTime2_F, obj_T:$xRestTime2_T});
    }
    if (xRestTime3_F != null || xRestTime3_T != null) {
        <%
        '・休憩３の入力順チェック
        '  ※休憩１＆休憩２未入力で休憩３入力はＮＧ
        %>
        if (xRestTime1_F == null || xRestTime2_F == null) {
            if (vStrict) {
                alert("休憩時間の入力順が不正です。");
                if (xRestTime1_F != null) {
                    csFocus($xRestTime2_F);
                } else {
                    csFocus($xRestTime1_F);
                }
            } else {
                //csConsoleLog("休憩時間の入力順が不正です。", $xRestTime3_F.attr("id"));
                if (xRestTime1_F == null) {
                    $xRestTime1_F.addClass("hasError");
                    $xRestTime1_T.addClass("hasError");
                }
                if (xRestTime2_F == null) {
                    $xRestTime2_F.addClass("hasError");
                    $xRestTime2_T.addClass("hasError");
                }
            }
            return false;
        }
        <%'・休憩３(開始時刻)：必須チェック '%>
        if (vStrict) {
            if (!cfValidateIsBlank_jQueryObj($xRestTime3_F, "シフト休憩時間3(開始時刻)")) {
                return false;
            }
        } else {
            if (xRestTime3_F == null) {
                //csConsoleLog("シフト休憩時間3(開始時刻)を入力してください。", $xRestTime3_F.attr("id"));
                $xRestTime3_F.addClass("hasError");
                return false;
            }
        }
        <%'・休憩３(開始時刻)：時刻妥当性チェック '%>
        if (!cfValidateIsTime2_jQueryObj($xRestTime3_F, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 0)) {
            return false;
        }
        <%'・休憩３(終了時刻)：必須チェック '%>
        if (vStrict) {
            if (!cfValidateIsBlank_jQueryObj($xRestTime3_T, "シフト休憩時間3(終了時刻)")) {
                return false;
            }
        } else {
            if (xRestTime3_T == null) {
                //csConsoleLog("シフト休憩時間3(終了時刻)を入力してください。", $xRestTime3_T.attr("id"));
                $xRestTime3_T.addClass("hasError");
                return false;
            }
        }
        <%'・休憩３(終了時刻)：時刻妥当性チェック '%>
        if (!cfValidateIsTime2_jQueryObj($xRestTime3_T, apMeisaiSearchKintaiKihon.intRestMarumeMinute, 1)) {
            return false;
        }
        <%
        '・休憩３：範囲チェック
        '  例）シフト開始時間を04:00として・・・
        '  例１）08:00出勤～20:00退勤、15:00～12:00の休憩のシフトはＮＧ（休憩３開始時刻≧休憩３終了時刻）
        '  例２）08:00出勤～20:00退勤、07:00～12:00の休憩のシフトはＮＧ（休憩３開始時刻≦出勤時刻）
        '  例３）08:00出勤～20:00退勤、18:00～20:30の休憩のシフトはＮＧ（退勤時刻≦休憩３終了時刻）
        %>
        if (xRestTime3_F >= xRestTime3_T || xRestTime3_F <= xWorkTime_F || xWorkTime_T <= xRestTime3_T) {
            if (vStrict) {
                alert("休憩時間は出退勤時間外の入力はできません。\r\n(※「出勤=休憩開始」「退勤=休憩終了」は無効です)");
                csFocus($xRestTime3_F);
            } else {
                //csConsoleLog("休憩時間は出退勤時間外の入力はできません。(※「出勤=休憩開始」「退勤=休憩終了」は無効です)", $xRestTime3_F.attr("id"));
                $xRestTime3_F.addClass("hasError");
                $xRestTime3_T.addClass("hasError");
            }
            return false;
        }
        <%
        '・休憩３：順序チェック
        '  例）シフト開始時間を04:00として・・・08:00出勤～20:00退勤、15:00～16:00休憩１、17:00～18:00休憩２、12:00～13:00休憩２の休憩のシフトはＮＧ（休憩１＜休憩２＜休憩３にすると通る）
        %>
        if (xRestTime3_F < xRestTime1_F || xRestTime3_F < xRestTime2_F) {
            if (vStrict) {
                alert("休憩時間の入力順が不正です。");
                csFocus($xRestTime3_F);
            } else {
                //csConsoleLog("休憩時間の入力順が不正です。", $xRestTime3_F.attr("id"));
                $xRestTime3_F.addClass("hasError");
                $xRestTime3_T.addClass("hasError");
            }
            return false;
        } else {
            <%
            '・休憩３：重複チェック
            '  例）シフト開始時間を04:00として・・・
            '  例１）08:00出勤～20:00退勤、12:00～15:00休憩１、17:00～18:00休憩２、14:00～16:00休憩３の休憩のシフトはＮＧ（実際には順序チェックでＮＧ済）
            '  例２）08:00出勤～20:00退勤、12:00～13:00休憩１、15:00～16:00休憩２、16:00～18:00休憩３の休憩のシフトはＮＧ（休憩２と休憩３の間が必要）
            %>
            if (xRestTime3_F <= xRestTime1_T || xRestTime3_F <= xRestTime2_T) {
                if (vStrict) {
                    alert("重複する時間は入力できません。");
                    csFocus($xRestTime3_F);
                } else {
                    //csConsoleLog("重複する時間は入力できません。", $xRestTime3_F.attr("id"));
                    $xRestTime3_F.addClass("hasError");
                    $xRestTime3_T.addClass("hasError");
                }
                return false;
            }
        }
        xRestTimeList.push({time_F:xRestTime3_F, time_T:xRestTime3_T, obj_F:$xRestTime3_F, obj_T:$xRestTime3_T});
    }
    <%'応援時間チェック'%>
    var OUEN_LENGTH = vOuenDataList.length;
    if (OUEN_LENGTH > 0) {
        var xOuenTime_F;
        var xOuenTime_T;
        var xOuenTimeBList = [];
        var xOuenTimeAList = [];
        for (var xIdxOuen = 0; xIdxOuen < OUEN_LENGTH; xIdxOuen++) {
            xOuenTime_F = afConvertWorkTimeMinute(vOuenDataList[xIdxOuen].workTime_F);
            xOuenTime_T = afConvertWorkTimeMinute(vOuenDataList[xIdxOuen].workTime_T);
            <%
            '・応援時間と出勤時刻の境界チェック
            '  例）シフト開始時間を04:00として・・・07:00～09:00応援、08:00出勤、のシフトはＮＧ
            %>
            if (xOuenTime_F <= xWorkTime_F && xWorkTime_F < xOuenTime_T) {
                if (vStrict) {
                    alert("出退勤時間の入力が不正です。応援時間内となる時間は設定できません。");
                    csFocus($xWorkTime_F);
                } else {
                    //csConsoleLog("出退勤時間の入力が不正です。応援時間内となる時間は設定できません。", $xWorkTime_F.attr("id"));
                    $xWorkTime_F.addClass("hasError");
                }
                return false;
            }
            <%
            '・応援時間と退勤時刻の境界チェック
            '  例）シフト開始時間を04:00として・・・07:00～12:00応援、12:00退勤のシフトはＮＧ
            %>
            if (xOuenTime_F < xWorkTime_T && xWorkTime_T <= xOuenTime_T) {
                if (vStrict) {
                    alert("出退勤時間の入力が不正です。応援時間内となる時間は設定できません。");
                    csFocus($xWorkTime_T);
                } else {
                    //csConsoleLog("出退勤時間の入力が不正です。応援時間内となる時間は設定できません。", $xWorkTime_T.attr("id"));
                    $xWorkTime_T.addClass("hasError");
                }
                return false;
            }
            <%
            '・応援時間と休憩時間の境界チェック
            %>
            if (xWorkTime_F <= xOuenTime_F && xOuenTime_T <= xWorkTime_T) {
                for (var xIdxRest = 0; xIdxRest < xRestTimeList.length; xIdxRest++) {
                    var xRestTime = xRestTimeList[xIdxRest];
                    <%
                    '・応援時間と休憩時間(開始時刻)の境界チェック
                    '  例）シフト開始時間を04:00として・・・07:00～09:00応援、08:00休憩開始、のシフトはＮＧ
                    %>
                    if (xOuenTime_F <= xRestTime.time_F && xRestTime.time_F < xOuenTime_T) {
                        if (vStrict) {
                            alert("休憩時間の入力が不正です。応援時間内となる時間は設定できません。");
                            csFocus(xRestTime.obj_F);
                        } else {
                            //csConsoleLog("休憩時間の入力が不正です。応援時間内となる時間は設定できません。", xRestTime.obj_F.attr("id"));
                            xRestTime.obj_F.addClass("hasError");
                        }
                        return false;
                    }
                    <%
                    '・応援時間と休憩時間(終了時刻)の境界チェック
                    '  例）シフト開始時間を04:00として・・・07:00～12:00応援、12:00休憩終了のシフトはＮＧ
                    %>
                    if (xOuenTime_F < xRestTime.time_T && xRestTime.time_T <= xOuenTime_T) {
                        if (vStrict) {
                            alert("休憩時間の入力が不正です。応援時間内となる時間は設定できません。");
                            csFocus(xRestTime.obj_T);
                        } else {
                            //csConsoleLog("休憩時間の入力が不正です。応援時間内となる時間は設定できません。", xRestTime.obj_T.attr("id"));
                            xRestTime.obj_T.addClass("hasError");
                        }
                        return false;
                    }
                }
            } else {
                if (xOuenTime_F < xWorkTime_F) {
                    <%'休憩カウント用：シフト開始時間より前リストに格納'%>
                    xOuenTimeBList.push({time_F:xOuenTime_F, time_T:xOuenTime_T});
                } else {
                    <%'休憩カウント用：シフト開始時間より後リストに格納'%>
                    xOuenTimeAList.push({time_F:xOuenTime_F, time_T:xOuenTime_T});
                }
            }
        }
        <%'応援の休憩カウント："前の終了時間＜次の開始時間"ならばその間が休憩時間'%>
        var xOuenRestCount = 0;
        <%'休憩カウント：シフト開始時間より前'%>
        xOuenTimeBList.sort(function(vObj1, vObj2){return (vObj2.time_F - vObj1.time_F)});
        for (var xIdx = 0; xIdx < xOuenTimeBList.length; xIdx++) {
            if (xIdx == 0) {
                if (xOuenTimeBList[xIdx].time_T < xWorkTime_F) {
                    xOuenRestCount++;
                }
            } else {
                if (xOuenTimeBList[xIdx].time_T < xOuenTimeBList[xIdx - 1].time_F) {
                    xOuenRestCount++;
                }
            }
        }
        <%'休憩カウント：シフト開始時間より後'%>
        xOuenTimeAList.sort(function(vObj1, vObj2){return (vObj1.time_F - vObj2.time_F)});
        for (var xIdx = 0; xIdx < xOuenTimeAList.length; xIdx++) {
            if (xIdx == 0) {
                if (xWorkTime_T < xOuenTimeAList[xIdx].time_F) {
                    xOuenRestCount++;
                }
            } else {
                if (xOuenTimeAList[xIdx - 1].time_T < xOuenTimeAList[xIdx].time_F) {
                    xOuenRestCount++;
                }
            }
        }
        <%
        '・休憩回数チェック
        '  ※入力した休憩時間と応援時間との間の時間が全て休憩時間。これが合わせて３つまで。
        %>
        if (xRestTimeList.length + xOuenRestCount > 3) {
            if (vStrict) {
                alert("シフト時間の設定ができません。\r\n※休憩となる時間帯は　３つ　まで");
                csFocus($xWorkTime_F);
            } else {
                //csConsoleLog("シフト時間の設定ができません。※休憩となる時間帯は　３つ　まで。", $xWorkTime_F.attr("id"));
                $xWorkTime_F.addClass("hasError");
                $xWorkTime_T.addClass("hasError");
                $xRestTime1_F.addClass("hasError");
                $xRestTime1_T.addClass("hasError");
                $xRestTime2_F.addClass("hasError");
                $xRestTime2_T.addClass("hasError");
                $xRestTime3_F.addClass("hasError");
                $xRestTime3_T.addClass("hasError");
            }
            return false;
        }
    }
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : afConvertWorkTimeMinute
'*  機能概要    : 時刻文字列をシフト開始時間を起点０とした分に変換する
'*  引数        : vTime  : HH:MM形式の時刻文字列
'*              : vIsEnd : シフト終了時間の場合True
'*  戻り値      : シフト開始時間を起点とした数値（分）またはnull
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afConvertWorkTimeMinute(vTime, vIsEnd) {
    if (vTime.search(":") != 2) {
        return null;
    }
    var xMoment = moment(apMeisaiSearchKintaiKihon.strShiftBeginTime, "HH:mm")
    var xBase = xMoment.hour() * 60 + xMoment.minute();
    try {
        var xMinute = (((vTime.substr(0,2) - 0) * 60) + (vTime.substr(3,2) - 0)) % 1440;
        if (vIsEnd && xMinute == xBase) {
            return 1440;
        }
        if (xMinute >= xBase) {
            return xMinute - xBase;
        } else {
            return xMinute - xBase + 1440;
        }
    } catch (e) {
        return null;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asSetting_ShiftOfDay
'*  機能概要    : 『設定』（ボタン）押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************
%>
function asSetting_ShiftOfDay() {
    var xintWorkKubun = $("#intWorkKubun_ShiftOfDay").val();
    var xintPatternCd = $("#intShiftPattern_ShiftOfDay").val();
    var xWorkKubunType = afGetWorkKubunType(xintWorkKubun);
    var xShiftData_ShiftOfDay = apMeisaiSearchResult.jugyoinDataList[apShiftOfDay.Row].shiftData[apShiftOfDay.Col];
    if (xShiftData_ShiftOfDay.ouenData.length > 0) {
        if ($("#strWorkTime_F_ShiftOfDay").val() == "" && $("#strWorkTime_T_ShiftOfDay").val() == "") {
            xintPatternCd = 0;
        }
    }
    xShiftData_ShiftOfDay.workKubun = xintWorkKubun;
    switch(xWorkKubunType) {
    case 0:
        xShiftData_ShiftOfDay.patternCd = xintPatternCd;
        xShiftData_ShiftOfDay.workTime_F = $("#strWorkTime_F_ShiftOfDay").val();
        xShiftData_ShiftOfDay.workTime_T = $("#strWorkTime_T_ShiftOfDay").val();
        xShiftData_ShiftOfDay.restTime1_F = $("#strRestTime1_F_ShiftOfDay").val();
        xShiftData_ShiftOfDay.restTime1_T = $("#strRestTime1_T_ShiftOfDay").val();
        xShiftData_ShiftOfDay.restTime2_F = $("#strRestTime2_F_ShiftOfDay").val();
        xShiftData_ShiftOfDay.restTime2_T = $("#strRestTime2_T_ShiftOfDay").val();
        xShiftData_ShiftOfDay.restTime3_F = $("#strRestTime3_F_ShiftOfDay").val();
        xShiftData_ShiftOfDay.restTime3_T = $("#strRestTime3_T_ShiftOfDay").val();
        break;
    case 1:
        xShiftData_ShiftOfDay.patternCd = 0;
        xShiftData_ShiftOfDay.workTime_F = "";
        xShiftData_ShiftOfDay.workTime_T = "";
        xShiftData_ShiftOfDay.restTime1_F = "";
        xShiftData_ShiftOfDay.restTime1_T = "";
        xShiftData_ShiftOfDay.restTime2_F = "";
        xShiftData_ShiftOfDay.restTime2_T = "";
        xShiftData_ShiftOfDay.restTime3_F = "";
        xShiftData_ShiftOfDay.restTime3_T = "";
        break;
    }
    var xHtml = asGetWorkSymbolHtml(xintWorkKubun, xintPatternCd, xShiftData_ShiftOfDay.workTime_F, xShiftData_ShiftOfDay.workTime_T, apShiftOfDay.Row, apShiftOfDay.Col);
    <%'HTML更新'%>
    switch (apMeisaiSearchResult.intInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        $("#blnDay" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).prop("checked", (xintWorkKubun != <% = P_CON_WORK_KUBUN_PUBLIC_HOLIDAY %>));
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        $("#strWorkTime_F_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.workTime_F);
        $("#strWorkTime_T_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.workTime_T);
        $("#strRestTime1_F_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.restTime1_F);
        $("#strRestTime1_T_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.restTime1_T);
        $("#strRestTime2_F_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.restTime2_F);
        $("#strRestTime2_T_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.restTime2_T);
        $("#strRestTime3_F_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.restTime3_F);
        $("#strRestTime3_T_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).val(xShiftData_ShiftOfDay.restTime3_T);
        if (apMeisaiSearchResult.jugyoinDataList[apShiftOfDay.Row].shiftData[apShiftOfDay.Col].ouenData.length == 0 &&
            !((apMeisaiSearchResult.intInputRestTime < <% = P_CON_INPUT_REST_TIME_1TO1 %> && xShiftData_ShiftOfDay.restTime1_F != "") ||
              (apMeisaiSearchResult.intInputRestTime < <% = P_CON_INPUT_REST_TIME_1TO2 %> && xShiftData_ShiftOfDay.restTime2_F != "") ||
              (apMeisaiSearchResult.intInputRestTime < <% = P_CON_INPUT_REST_TIME_1TO3 %> && xShiftData_ShiftOfDay.restTime3_F != "")) && xHtml != "<% = P_CON_WORK_SYMBOL_HOLIDAY %>") {
            $("#idTextWorkTime_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #idTextRestTime1_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #idTextRestTime2_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #idTextRestTime3_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #lblRestSymbol1_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #lblRestSymbol2_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #lblRestSymbol3_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).show();
            $("#lblWorkTime_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #lblRestTime1_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #lblRestTime2_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #lblRestTime3_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).text("").hide();
        } else {
            $("#idTextWorkTime_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #idTextRestTime1_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #idTextRestTime2_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col
            + ", #idTextRestTime3_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).hide();
            var xLabelWorkTime, xLabelRestTime1, xLabelRestTime2, xLabelRestTime3;
            if (xShiftData_ShiftOfDay.workTime_F == "") {
                xLabelWorkTime = ""
            } else {
                xLabelWorkTime = xShiftData_ShiftOfDay.workTime_F + " ～ " + xShiftData_ShiftOfDay.workTime_T
            }
            if (xShiftData_ShiftOfDay.restTime1_F == "") {
                xLabelRestTime1 = "";
                $("#lblRestSymbol1_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).hide();
            } else {
                xLabelRestTime1 = xShiftData_ShiftOfDay.restTime1_F + " ～ " + xShiftData_ShiftOfDay.restTime1_T;
                $("#lblRestSymbol1_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).show();
            }
            if (xShiftData_ShiftOfDay.restTime2_F == "") {
                xLabelRestTime2 = "";
                $("#lblRestSymbol2_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).hide();
            } else {
                xLabelRestTime2 = xShiftData_ShiftOfDay.restTime2_F + " ～ " + xShiftData_ShiftOfDay.restTime2_T;
                $("#lblRestSymbol2_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).show();
            }
            if (xShiftData_ShiftOfDay.restTime3_F == "") {
                xLabelRestTime3 = "";
                $("#lblRestSymbol3_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).hide();
            } else {
                xLabelRestTime3 = xShiftData_ShiftOfDay.restTime3_F + " ～ " + xShiftData_ShiftOfDay.restTime3_T;
                $("#lblRestSymbol3_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).show();
            }
            $("#lblWorkTime_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).text(xLabelWorkTime).show().removeClass("hasError");
            $("#lblRestTime1_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).text(xLabelRestTime1).show().removeClass("hasError");
            $("#lblRestTime2_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).text(xLabelRestTime2).show().removeClass("hasError");
            $("#lblRestTime3_" + apShiftOfDay.Row + "_" + apShiftOfDay.Col).text(xLabelRestTime3).show().removeClass("hasError");
        }
        break;
    }
    asChangeCheckbox_ManipulateHtml(xHtml, apShiftOfDay.Row, apShiftOfDay.Col);
    apMeisaiSearchResult.jugyoinDataList[apShiftOfDay.Row].shiftData[apShiftOfDay.Col].settingKubun = <% = P_CON_SETTING_KUBUN_MODIFIED %>;
    if (apMeisaiSearchResult.blnCalculateTiming) {
        <%'（１）労働時間再計算'%>
        asCalculateWorkTime(apShiftOfDay.Row);
    }
    <%'DBとの同期'%>
    asSyncDatabaseDay(apShiftOfDay.Row, apShiftOfDay.Col);
    <%'レイヤを閉じる'%>
    cfClosePopup();
}
<%'

'******
'*----- 再計算系関数
'******



'************************************************************************
'*  JS関数名    : asReCaluculation
'*  機能概要    : 再計算ボタン押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.9.03  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asReCaluculation() {
    for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            if (!afValidateInputTime(null, xRow, xCol, true)) {
                return;
            }
        }
    }
    if (false && apMeisaiSearchResult.blnShowTotalInfo) {
        if (!confirm("処理に時間がかかりますがよろしいですか？")) {
            return;
        }
    }
    if (!apMeisaiSearchResult.blnCalculateTiming) {
        <%'（１）労働時間再計算'%>
        for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
            asCalculateWorkTime(xRow);
        }
    }
    switch (apMeisaiSearchResult.intInputMethod) {
    case <% = P_CON_INPUT_METHOD_SHIFT_PATTERN %>:
        <%'（２）シフトパターン別のシフト人数再計算'%>
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            for (var xIdx = 0; xIdx < apMeisaiSearchResult.PATTERN_COUNT; xIdx++) {
                var xPatternCd = apMeisaiSearchResult.patternInfoList[xIdx].patternCd;
                $("#cell_PatternMeisai" + xIdx + "_" + xCol).text(afCountShiftPattern(xPatternCd, xCol));
            }
            var xIdx = apMeisaiSearchResult.PATTERN_COUNT;
            $("#cell_PatternMeisai" + xIdx + "_" + xCol).text(afCountShiftNoPattern(xCol));
        }
        break;
    case <% = P_CON_INPUT_METHOD_TIME_HHMM %>:
        <%'（３）シフト時間帯別のシフト人数再計算'%>
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            for (var xIdx = 0; xIdx < apMeisaiSearchResult.TIME_ZONE_COUNT; xIdx++) {
                var xTimeZone_F = apMeisaiSearchResult.timeZoneList[xIdx].timeZone_F;
                var xTimeZone_T = apMeisaiSearchResult.timeZoneList[xIdx].timeZone_T;
                $("#cell_TimeZoneMeisai" + xIdx + "_" + xCol).text(afCountTimeZone(xTimeZone_F, xTimeZone_T, xCol));
            }
        }
        break;
    }
    if (apMeisaiSearchResult.blnShowSumNumber) {
        <%'（４）合計シフト人数再計算'%>
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            $("#cell_PatternMeisai_SumNumber_" + xCol).text(afCountShiftSumNumber(xCol));
        }
    }
    if (apMeisaiSearchResult.blnShowSumHour) {
        <%'（５）合計シフト時間再計算'%>
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            <%	If (apintTimeDisp = P_CON_TIMEDISP_10) Then%>
                //10進
                $("#cell_PatternMeisai_SumHour_" + xCol).text(afCaluculateSumHour(xCol));
            <%	Else%>
                //60進
               $("#cell_PatternMeisai_SumHour_" + xCol).text(afConvertDecimalToSexagesimal(afCaluculateSumHour(xCol)));
            <%	End If%>
        }
    }
    if (apMeisaiSearchResult.blnShowTotalInfo) {
        <%'（６）総計情報再計算(Ajax)'%>
        var xDataMap = {
             strLogName         : "<% = apstrLogName %>"
            ,strWorkCreateDate  : apMeisaiSearchResult.strWorkCreateDate
            ,targetKikanFrom    : apMeisaiSearchResult.dateTargetKikanFrom
            ,targetKikanTo      : apMeisaiSearchResult.dateTargetKikanTo
            ,lngKigyo           : apMeisaiSearchResult.lngKigyo
            ,intTenpoCd         : apMeisaiSearchResult.intTenpoCd
            ,intBusho           : apMeisaiSearchResult.intBusho
        };
        $.ajax({
            url: "../tef210/totalInfo_ajax.asp",
            data: xDataMap,
            success: function(text, textStatus) {
                asConsoleLog(text);
                try {
                    var xResult = $.parseJSON(text);
                    if (xResult.intResultCode == <% = G_CON_RESULT_CODE_SUCCESSFUL %>) {
                        <%	If (apintTimeDisp = P_CON_TIMEDISP_10) Then%>
                            //10進
                            $("#idTotalWorkTime").text(xResult.strTotalWorkTime);
                        <%	Else%>
                            //60進
                            $("#idTotalWorkTime").text(afConvertDecimalToSexagesimal(xResult.strTotalWorkTime));
                        <%	End If%>
                        $("#idTotalShiftJinkenHi").text(xResult.strTotalShiftJinkenHi);
                        $("#idRateOfShiftJinkenHi").text(xResult.strRateOfShiftJinkenHi);
                    } else {
                        asShowMessage("<%= MSG_ERR001%>");
                    }
                } catch (e) {
                    asShowMessage("<%= MSG_ERR001%>");
                    asConsoleLog(e);
                }
            },
            error: function(xhr, textStatus, errorThrown) {
                <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
                asConsoleLog(xhr);
                asConsoleLog(errorThrown);
            },
            complete: function(xhr, textStatus) {
                csSessionCheck_Ajax(xhr.responseText);
            }
        });
    }
}


<%'
'************************************************************************
'*  JS関数名    : asCalculateWorkTime
'*  機能概要    : 労働時間の再計算
'*  引数        : vRow : 行INDEX(従業員と対応)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.9.03  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asCalculateWorkTime(vRow) {

    <%	If (apintTimeDisp = P_CON_TIMEDISP_10) Then%>
        //10進
        $("#cell_JugyoinWorkTime_" + vRow).text(afCalculateWorkTime(vRow));
    <%	Else %>
        //60進
        $("#cell_JugyoinWorkTime_" + vRow).text(afConvertDecimalToSexagesimal(afCalculateWorkTime(vRow)));
		    
	<%	End If%>

	}
<%'
'************************************************************************
'*  JS関数名    : afConvertDecimalToSexagesimal
'*  機能概要    : 時間表示を10進法から60進法に変換
'*  引数        : vTime10 : 10進法の時間
'*  戻り値      : 60進法の時間
'*  備考        : 
'*  更新履歴    : Rev 15.9.3 №15_035 店舗ごとに部署作成・時間表記対応 新規作成 by 佐藤
'************************************************************************
%>
function afConvertDecimalToSexagesimal(vTime10) {
    var xTime60 = 0;

    if (vTime10 - Math.floor(vTime10) == 0) {
        xTime60 = Math.floor(vTime10) + ':' + '00';
    }else{
        xTime60 = Math.round(((vTime10 - Math.floor(vTime10)) * 0.6) * 100) / 100;
        xTime60 = String(xTime60) + '0';
        xTime60 = cfNumericToCommaString(Math.floor(vTime10),0) + ':' + String(xTime60).substring(2,4);
    }

    return xTime60;

}
<%'
'************************************************************************
'*  JS関数名    : afCalculateWorkTime
'*  機能概要    : 労働時間の再計算
'*  引数        : vRow : 行INDEX(従業員と対応)
'*  戻り値      : 労働時間
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afCalculateWorkTime(vRow) {
    var xMinute = 0;
    for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
        xMinute += afCalculateWorkMinute(vRow, xCol);
    }
    var xHour = Math.round(xMinute * 100 / 60) / 100;
    return cfNumericToCommaString(xHour, 2);
}
<%'
'************************************************************************
'*  JS関数名    : afCalculateTimeDiff
'*  機能概要    : 時刻の差(分)の算出
'*  引数        : vTime_F : 開始時刻"HH:MM"
'*              : vTime_T : 終了時刻"HH:MM"
'*  戻り値      : 労働時間(分)
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afCalculateTimeDiff(vTime_F, vTime_T) {
    var xMinute_F = (vTime_F.substr(0,2) - 0) * 60 + (vTime_F.substr(3,2) - 0);
    var xMinute_T = (vTime_T.substr(0,2) - 0) * 60 + (vTime_T.substr(3,2) - 0);
    if (xMinute_F <= xMinute_T) {
        return (xMinute_T - xMinute_F);
    } else {
        return (xMinute_T - xMinute_F) + 1440;
    }
}
<%'
'************************************************************************
'*  JS関数名    : afCalculateWorkMinute
'*  機能概要    : 労働時間(分)の算出
'*  引数        : vRow : 行INDEX(従業員と対応)
'*              : vCol : 列INDEX(日付と対応)
'*  戻り値      : 労働時間(分)
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afCalculateWorkMinute(vRow, vCol) {
    var xshiftData = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol];
    var xWorkMinute = 0;
    if (xshiftData.workTime_F != "") {
        if (xshiftData.restTime1_F == "") {
            xWorkMinute += afCalculateTimeDiff(xshiftData.workTime_F, xshiftData.workTime_T);
        } else {
            xWorkMinute += afCalculateTimeDiff(xshiftData.workTime_F, xshiftData.restTime1_F);
            if (xshiftData.restTime2_F == "") {
                xWorkMinute += afCalculateTimeDiff(xshiftData.restTime1_T, xshiftData.workTime_T);
            } else {
                xWorkMinute += afCalculateTimeDiff(xshiftData.restTime1_T, xshiftData.restTime2_F);
                if (xshiftData.restTime3_F == "") {
                    xWorkMinute += afCalculateTimeDiff(xshiftData.restTime2_T, xshiftData.workTime_T);
                } else {
                    xWorkMinute += afCalculateTimeDiff(xshiftData.restTime2_T, xshiftData.restTime3_F);
                    xWorkMinute += afCalculateTimeDiff(xshiftData.restTime3_T, xshiftData.workTime_T);
                }
            }
        }
    }
    apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol].workMinute = xWorkMinute;
    return xWorkMinute;
}
<%'
'************************************************************************
'*  JS関数名    : afCountShiftPattern
'*  機能概要    : シフトパターンのカウント処理
'*  引数        : vPatternCd : シフトパターンCD
'*              : vCol       : 列INDEX(日付と対応)
'*  戻り値      : シフトパターンのカウント
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afCountShiftPattern(vPatternCd, vCol) {
    var xResult = 0;
    for (var xIdx = 0; xIdx < apMeisaiSearchResult.JUGYOIN_COUNT; xIdx++) {
        if (apMeisaiSearchResult.jugyoinDataList[xIdx].shiftData[vCol].patternCd == vPatternCd) {
            xResult++;
        }
    }
    return xResult;
}
<%'
'************************************************************************
'*  JS関数名    : afCountShiftNoPattern
'*  機能概要    : パターン外のカウント処理
'*  引数        : vCol       : 列INDEX(日付と対応)
'*  戻り値      : パターン外のカウント
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afCountShiftNoPattern(vCol) {
    var xResult = 0;
    for (var xIdx = 0; xIdx < apMeisaiSearchResult.JUGYOIN_COUNT; xIdx++) {
        if (apMeisaiSearchResult.jugyoinDataList[xIdx].shiftData[vCol].patternCd == 0 &&
            apMeisaiSearchResult.jugyoinDataList[xIdx].shiftData[vCol].workTime_F != "") {
            xResult++;
        }
    }
    return xResult;
}

<%'
'************************************************************************
'*  JS関数名    : afCountTimeZone
'*  機能概要    : 時間帯のカウント処理
'*  引数        : vTimeZone_F : 開始時刻
'*              : vTimeZone_T : 終了時刻
'*              : vCol        : 列INDEX(日付と対応)
'*  戻り値      : 時間帯のカウント
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
%>
function afCountTimeZone(vTimeZone_F, vTimeZone_T, vCol) {
    var xResult = 0;
    var xTimeZoneMinute_F = afConvertMinute(vTimeZone_F);
    var xTimeZoneMinute_T = afConvertMinute(vTimeZone_T);
    
    if (xTimeZoneMinute_F != null && xTimeZoneMinute_T != null) {
        for (var xIdx = 0; xIdx < apMeisaiSearchResult.JUGYOIN_COUNT; xIdx++) {
            var xWorkTimeMinute_F = afConvertMinute(apMeisaiSearchResult.jugyoinDataList[xIdx].shiftData[vCol].workTime_F);
            var xWorkTimeMinute_T = afConvertMinute(apMeisaiSearchResult.jugyoinDataList[xIdx].shiftData[vCol].workTime_T);
            if (xWorkTimeMinute_F != null && xWorkTimeMinute_T != null) {
                if (xTimeZoneMinute_F == xTimeZoneMinute_T) {
                    xResult++;
                } else if (xTimeZoneMinute_F < xTimeZoneMinute_T) {
                    <%
                    '「時間帯の開始時刻＜時間帯の終了時刻」なので以下のいずれかでカウント
                    '・出勤が時間帯の期間に含まれる(時間帯の開始時刻≦出勤＜時間帯の終了時刻)
                    '・退勤が時間帯の期間に含まれる(時間帯の開始時刻＜退勤≦時間帯の終了時刻)
                    '・出勤～退勤が時間帯を含んでいるケース
                    '→(出勤≦時間帯の開始時刻＜時間帯の終了時刻≦退勤)
                    '→(00:00≦時間帯の開始時刻＜時間帯の終了時刻≦退勤＜出勤)
                    '→(退勤＜出勤≦時間帯の開始時刻＜時間帯の終了時刻≦24:00)
                    %>
                    if (xTimeZoneMinute_F <= xWorkTimeMinute_F && xWorkTimeMinute_F < xTimeZoneMinute_T) {
                        xResult++;
                    } else if (xTimeZoneMinute_F < xWorkTimeMinute_T && xWorkTimeMinute_T <= xTimeZoneMinute_T) {
                        xResult++;
                    } else if (xWorkTimeMinute_F <= xTimeZoneMinute_F && xTimeZoneMinute_T <= xWorkTimeMinute_T) {
                        xResult++;
                    } else if (xWorkTimeMinute_T < xWorkTimeMinute_F) {
                        if (xTimeZoneMinute_T <= xWorkTimeMinute_T) {
                            xResult++;
                        } else if (xWorkTimeMinute_F <= xTimeZoneMinute_F) {
                            xResult++;
                        }
                    }
                } else {
                    <%
                    '「時間帯の開始時刻＞時間帯の終了時刻」なので以下のいずれかでカウント
                    '・出勤が0:00～時間帯の終了時刻の期間に含まれる→(出勤 ＜ 時間帯の終了時刻)
                    '・退勤が時間帯の開始時刻～24:00の期間に含まれる→(時間帯の開始時刻 ＜ 退勤)
                    '・出勤～退勤が時間帯を含んでいるケース→(出勤 ≧ 退勤)
                    '(出勤 ≧ 退勤) Or (時間帯の開始時刻 ＜ 退勤) Or (出勤 ＜ 時間帯の終了時刻)
                    %>
                    if ((xWorkTimeMinute_F >= xWorkTimeMinute_T) || (xTimeZoneMinute_F < xWorkTimeMinute_T) || (xWorkTimeMinute_F < xTimeZoneMinute_T)) {
                        xResult++;
                    }
                }
            }
        }
    }
    return xResult;
}

<%'
'************************************************************************
'*  JS関数名    : afCountShiftSumNumber
'*  機能概要    : 合計シフト人数のカウント処理
'*  引数        : vCol       : 列INDEX(日付と対応)
'*  戻り値      : 合計シフト人数のカウント
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afCountShiftSumNumber(vCol) {
    var xResult = 0;
    for (var xIdx = 0; xIdx < apMeisaiSearchResult.JUGYOIN_COUNT; xIdx++) {
        if (apMeisaiSearchResult.jugyoinDataList[xIdx].shiftData[vCol].patternCd > 0 ||
            apMeisaiSearchResult.jugyoinDataList[xIdx].shiftData[vCol].workTime_F != "") {
            xResult++;
        }
    }
    return xResult;
}
<%'
'************************************************************************
'*  JS関数名    : afCaluculateSumHour
'*  機能概要    : 合計シフト時間のカウント処理
'*  引数        : vCol       : 列INDEX(日付と対応)
'*  戻り値      : 合計シフト時間のカウント
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afCaluculateSumHour(vCol) {
    var xMinute = 0;
    for (var xRow = 0; xRow < apMeisaiSearchResult.JUGYOIN_COUNT; xRow++) {
        if (apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[vCol].hasOwnProperty("workMinute")) {
            xMinute += apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[vCol].workMinute;
        } else {
            xMinute += afCalculateWorkMinute(xRow, vCol);
        }
    }
    var xHour = Math.round(xMinute * 100 / 60) / 100;
    return cfNumericToCommaString(xHour, 2);
}
<%'
'************************************************************************
'*  JS関数名    : afConvertMinute
'*  機能概要    : 時刻文字列を0:00を起点０とした分に変換する
'*  引数        : vTime  : HH:MM形式の時刻文字列
'*  戻り値      : 0:00を起点０とした数値（分）またはnull
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
function afConvertMinute(vTime) {
    if (vTime.search(":") != 2) {
        return null;
    }
    try {
        return (((vTime.substr(0,2) - 0) * 60) + (vTime.substr(3,2) - 0)) % 1440;
    } catch (e) {
        return null;
    }
}

<%'

'******
'*----- 同期処理系関数
'******


'************************************************************************
'*  JS関数名    : asSyncDatabaseDay
'*  機能概要    : 日付単位のDB同期処理
'*  引数        : vRow      : 行INDEX(従業員と対応)
'*              : vCol      : 列INDEX(日付と対応)
'*              : vIsMaster : 勤務区分(従業員マスタ)の場合true
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asSyncDatabaseDay(vRow, vCol, vIsMaster) {
    apModifyMeisaiFlag = true;
    var xMsec = (new Date()).getTime();
    var xSyncStatus = {
         isFinished         : false
        ,row                : vRow
        ,col                : vCol
        ,msec               : xMsec
        ,strLastUpdateDate  : apMeisaiSearchResult.strLastUpdateDate
        ,retryKey           : ""
    };
    <%'パラメータ取得 '%>
    var xMoment = moment(apMeisaiSearchResult.dateTargetKikanFrom, "YYYY/MM/DD");
    xMoment.add(+vCol, "days");
    var xTargetDate_F = xMoment.format("YYYY/MM/DD");
    var xTargetDate_T = xMoment.format("YYYY/MM/DD");
    var xShiftData = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[vCol];
    var xKey = vRow + "_" + vCol + "_" + xMsec;
    var xDataMap = {
         strLogName         : "<% = apstrLogName %>"
        ,intSyncType        : <% = P_CON_SYNC_TYPE_DAY %>
        ,strWorkCreateDate  : apMeisaiSearchResult.strWorkCreateDate
        ,targetKikanFrom    : apMeisaiSearchResult.dateTargetKikanFrom
        ,targetKikanTo      : apMeisaiSearchResult.dateTargetKikanTo
        ,lngKigyo           : apMeisaiSearchResult.lngKigyo
        ,intTenpoCd         : apMeisaiSearchResult.intTenpoCd
        ,intBusho           : apMeisaiSearchResult.intBusho
        ,shainCd            : apMeisaiSearchResult.jugyoinDataList[vRow].shainCd
        ,targetDate_F       : xTargetDate_F
        ,targetDate_T       : xTargetDate_T
        ,workKubun          : xShiftData.workKubun
        ,patternCd          : xShiftData.patternCd
        ,workTime_F         : xShiftData.workTime_F
        ,workTime_T         : xShiftData.workTime_T
        ,restTime1_F        : xShiftData.restTime1_F
        ,restTime1_T        : xShiftData.restTime1_T
        ,restTime2_F        : xShiftData.restTime2_F
        ,restTime2_T        : xShiftData.restTime2_T
        ,restTime3_F        : xShiftData.restTime3_F
        ,restTime3_T        : xShiftData.restTime3_T
        ,ouenCount          : xShiftData.ouenData.length
        ,isMaster           : (vIsMaster ? 1 : 0)
        ,strKey             : xKey
        ,intFcMode          : apMeisaiSearchResult.intFcMode
    };
    asDebugShowMap(xDataMap, "asSyncDatabaseDay");
    asSyncDatabase(<% = P_CON_SYNC_TYPE_DAY %>, xKey, xSyncStatus, xDataMap, "");
}
<%'
'************************************************************************
'*  JS関数名    : asSyncDatabaseJugyoin
'*  機能概要    : 従業員単位のDB同期処理
'*  引数        : vRow          : 行INDEX(従業員と対応)
'*              : vSelectedInfo : 明細反映情報
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asSyncDatabaseJugyoin(vRow, vSelectedInfo) {
    apModifyMeisaiFlag = true;
    var xMsec = (new Date()).getTime();
    var xSyncStatus = {
         isFinished         : false
        ,row                : vRow
        ,col                : null
        ,msec               : xMsec
        ,strLastUpdateDate  : apMeisaiSearchResult.strLastUpdateDate
        ,retryKey           : ""
    };
    <%'パラメータ取得 '%>
    var xShiftData = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[0];
    if (!vSelectedInfo.isMaster) {
        for (var xCol = 0; xCol < apMeisaiSearchResult.DAY_COUNT; xCol++) {
            if (apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[xCol].workKubun == vSelectedInfo.workKubun &&
                apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[xCol].patternCd == vSelectedInfo.shiftPatternCode) {
                xShiftData = apMeisaiSearchResult.jugyoinDataList[vRow].shiftData[xCol];
                break;
            }
        }
    }
    var xKey = vRow + "_" + xMsec;
    var xDataMap = {
         strLogName         : "<% = apstrLogName %>"
        ,intSyncType        : <% = P_CON_SYNC_TYPE_JYUGYOIN %>
        ,strWorkCreateDate  : apMeisaiSearchResult.strWorkCreateDate
        ,targetKikanFrom    : apMeisaiSearchResult.dateTargetKikanFrom
        ,targetKikanTo      : apMeisaiSearchResult.dateTargetKikanTo
        ,lngKigyo           : apMeisaiSearchResult.lngKigyo
        ,intTenpoCd         : apMeisaiSearchResult.intTenpoCd
        ,intBusho           : apMeisaiSearchResult.intBusho
        ,shainCd            : apMeisaiSearchResult.jugyoinDataList[vRow].shainCd
        ,targetDate_F       : apMeisaiSearchResult.dateTargetKikanFrom
        ,targetDate_T       : apMeisaiSearchResult.dateTargetKikanTo
        ,workKubun          : xShiftData.workKubun
        ,patternCd          : xShiftData.patternCd
        ,workTime_F         : xShiftData.workTime_F
        ,workTime_T         : xShiftData.workTime_T
        ,restTime1_F        : xShiftData.restTime1_F
        ,restTime1_T        : xShiftData.restTime1_T
        ,restTime2_F        : xShiftData.restTime2_F
        ,restTime2_T        : xShiftData.restTime2_T
        ,restTime3_F        : xShiftData.restTime3_F
        ,restTime3_T        : xShiftData.restTime3_T
        ,isMaster           : (vSelectedInfo.isMaster ? 1 : 0)
        ,strKey             : xKey
        ,intFcMode          : apMeisaiSearchResult.intFcMode
    };
    asDebugShowMap(xDataMap, "asSyncDatabaseJugyoin");
    asSyncDatabase(<% = P_CON_SYNC_TYPE_JYUGYOIN %>, xKey, xSyncStatus, xDataMap, "");
}
<%'
'************************************************************************
'*  JS関数名    : asSyncDatabaseRestApply
'*  機能概要    : 休暇申請をDB反映
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asSyncDatabaseRestApply() {
    apModifyMeisaiFlag = true;
    var xMsec = (new Date()).getTime();
    var xSyncStatus = {
         isFinished         : false
        ,row                : null
        ,col                : null
        ,msec               : xMsec
        ,strLastUpdateDate  : apMeisaiSearchResult.strLastUpdateDate
        ,retryKey           : ""
    };
    <%'パラメータ取得 '%>
    var xKey = "" + xMsec;
    var xDataMap = {
         strLogName         : "<% = apstrLogName %>"
        ,intSyncType        : <% = P_CON_SYNC_TYPE_REST_APPLY %>
        ,strWorkCreateDate  : apMeisaiSearchResult.strWorkCreateDate
        ,targetKikanFrom    : apMeisaiSearchResult.dateTargetKikanFrom
        ,targetKikanTo      : apMeisaiSearchResult.dateTargetKikanTo
        ,lngKigyo           : apMeisaiSearchResult.lngKigyo
        ,intTenpoCd         : apMeisaiSearchResult.intTenpoCd
        ,intBusho           : apMeisaiSearchResult.intBusho
        ,targetDate_F       : apMeisaiSearchResult.dateTargetKikanFrom
        ,targetDate_T       : apMeisaiSearchResult.dateTargetKikanTo
        ,strKey             : xKey
        ,intFcMode          : apMeisaiSearchResult.intFcMode
    };
    asDebugShowMap(xDataMap, "asSyncDatabaseRestApply");
    asSyncDatabase(<% = P_CON_SYNC_TYPE_REST_APPLY %>, xKey, xSyncStatus, xDataMap, "");
}
<%'
'************************************************************************
'*  JS関数名    : asSyncDatabase
'*  機能概要    : DBとの同期処理
'*  引数        : vRow        : 行INDEX(従業員と対応)
'*              : vCol        : 列INDEX(日付と対応) ※行単位処理の場合null
'*              : vType       : 1:日付単位同期 or 2:従業員単位同期 or 3:休暇申請をDB反映
'*              : vKey        : 識別用のキー
'*              : vSyncStatus : 同期管理用のステータスオブジェクト
'*              : vDataMap    : 送信データオブジェクト
'*              : vRetryKey   : リトライキー
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asSyncDatabase(vType, vKey, vSyncStatus, vDataMap, vRetryKey) {
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    apSyncStatusTable[vType][vKey] = vSyncStatus;
    $.ajax({
        url: "../tef210/meisai_ajax_sync.asp",
        data: vDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text);
            try {
                var xResult = $.parseJSON(text);
                var xRetryKey = apSyncStatusTable[vType][xResult.strKey].retryKey;
                if (xResult.intResultCode == <% = G_CON_RESULT_CODE_SUCCESSFUL %>) {
                    if (xRetryKey) {
                        delete apSyncStatusTable[vType][xRetryKey];
                    }
                    delete apSyncStatusTable[vType][xResult.strKey];
                } else {
                    apSyncStatusTable[vType][xResult.strKey].isFinished = true;
                    if (xRetryKey) {
                        apSyncStatusTable[vType][xRetryKey].isFinished = true;
                    } else {
                        <%'同期失敗は１回リトライ'%>
                        var xMsec = (new Date()).getTime();
                        var xSyncStatus = {
                             isFinished         : false
                            ,row                : vSyncStatus.row
                            ,col                : vSyncStatus.col
                            ,msec               : xMsec
                            ,strLastUpdateDate  : apMeisaiSearchResult.strLastUpdateDate
                            ,retryKey           : xResult.strKey
                        }
                        var xKey;
                        var xDataMap = vDataMap;
                        switch (vType) {
                        case <% = P_CON_SYNC_TYPE_DAY %>:
                            xKey = vSyncStatus.row + "_" + vSyncStatus.col + "_" + xMsec;
                            break;
                        case <% = P_CON_SYNC_TYPE_JYUGYOIN %>:
                            xKey = vSyncStatus.row + "_" + xMsec;
                            break;
                        case <% = P_CON_SYNC_TYPE_REST_APPLY %>:
                            xKey = "" + xMsec;
                            break;
                        }
                        xDataMap["strKey"] = xKey;
                        asSyncDatabase(vType, xKey, xSyncStatus, xDataMap, vRetryKey);
                    }
                }
            } catch (e) {
                asShowMessage("<%= MSG_ERR001%>");
                asConsoleLog(e);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
        }
    });
}
// -->
</script>
<%
End Sub
%>
