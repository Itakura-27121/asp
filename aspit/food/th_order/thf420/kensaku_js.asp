<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '物流センターセレクトを使用
    Call csIncludeButsuryuCenter_thf420_SelectHeader_Param("lngButsuryuCenter_thf420", agblnDebugMode)

    '取扱商品グループセレクトを使用
    Call csIncludeToriatsukaiShohinGroup_thf420_SelectHeader_Param("lngToriatsukaiShohinGroup_thf420", agblnDebugMode)

    '業態発注分類セレクトを使用
    Call csIncludeHacchuBunrui_thf420_SelectHeader_Param("lngHacchuBunrui_thf420", agblnDebugMode)

    '仕入先セレクト・検索レイヤを使用
    Call csIncludeShiiresaki_thf420_SelectHeader_Param("lngShiiresaki_thf420", agblnDebugMode)
    Call csIncludeShiiresaki_thf420_SearchHeader_Param(False, agblnDebugMode)

    '配送パターンセレクトを使用
    Call csIncludeHaisou_pattern_thf420_SelectHeader_Param("lngHaisou_pattern_thf420", agblnDebugMode)

    '大分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("lngShokuzaiDaiBunrui", agblnDebugMode)
    Call csIncludeShokuzaiDaiBunruiSearchHeader_Param(False, agblnDebugMode)
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;
var apStockMoveInputParameter;  //在庫移動入力用パラメータ
var apOrderingAssumedDate;      //発注想定日
var apReferenceDate;            //基準日
var apDisplayPeriodCoveredFrom; //表示対象期間(From)

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apKensakuParameter.addCookieDef("lngDisplayOrder");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apOrderingAssumedDate = cfCreateDateObj("dateOrderingAssumedDate", "発注想定日", null, "<% cwStr(P_CON_MIN_YEAR)%>", "<% cwStr(P_CON_MAX_YEAR)%>");
    apDisplayPeriodCoveredFrom = cfCreateDateObj("dateDisplayPeriodCoveredFrom", "表示対象期間(From)", null, "<% cwStr(P_CON_MIN_YEAR)%>", "<% cwStr(P_CON_MAX_YEAR)%>");
    apDisplayPeriodCoveredFrom.setWeekNameFunc = apDisplayPeriodCoveredFrom.setWeekName;
    apDisplayPeriodCoveredFrom.setWeekName = asChangeDisplayPeriodCovered;
    apReferenceDate = cfCreateDateObj("dateReferenceDate", "基準日", null, "<% cwStr(P_CON_MIN_YEAR)%>", "<% cwStr(P_CON_MAX_YEAR)%>");
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgCmdSearch":                            <%'『検索実行』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'入力検索条件を検証する '%>
                if (!afValidateInput()) {
                    break;
                }
            
                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
            
                <%'検索実行 '%>
                asMeisaiSearch(0);
                break;
            case "imgCmdOrderEnteredSearch":                <%'『発注入力済検索』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'入力検索条件を検証する '%>
                if (!afValidateInput()) {
                    break;
                }
            
                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
            
                <%'検索実行 '%>
                asMeisaiSearch(1);
                break;
            case "imgCmdUpdate":                            <%'『更新』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'更新処理実行確認 '%>
                if (!confirm(MSG_COMF003)) {
                    break;
                }
            
                <%'明細更新実行 '%>
                asUpdate_Meisai();
                break;
            case "imgBtnSearchLayer":                       <%' 『検索条件開閉ボタン』（ボタン） '%>
                asChangeKensakuDisplay();
                break;
            case "imgOrderingAssumedDate_Calender":         <%' 『発注想定日』（カレンダー） '%>
                apOrderingAssumedDate.showCalendar();
                break;
            case "imgDisplayPeriodCoveredFrom_Calender":    <%' 『表示対象期間(From)』（カレンダー） '%>
                apDisplayPeriodCoveredFrom.showCalendar();
                break;
            case "imgReferenceDate_Calender":               <%' 『基準日』（カレンダー） '%>
                apReferenceDate.showCalendar();
                break;
            case "imgReset":                                <%' 『入力リセット』（ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    asInitialize(true);
                }
                break;
            case "imgColorDescription":                     <%' 『色説明』（ボタン） '%>
                <%'色説明レイヤ表示 '%>
                asShowLayer("divColorDescriptionLayer");
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'食材コード・指定方法 '%>
    $("#idIngredientsCodeShiteiMethod input[name=lngIngredientsCodeShiteiMethod]").click(asChangeIngredientsCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $("#dateOrderingAssumedDate_Y, #dateOrderingAssumedDate_M, #dateOrderingAssumedDate_D").change(apOrderingAssumedDate.setWeekName);                                          //発注想定日
    $("#dateDisplayPeriodCoveredFrom_Y, #dateDisplayPeriodCoveredFrom_M, #dateDisplayPeriodCoveredFrom_D, #lngDisplayPeriodCoveredWeeks").change(asChangeDisplayPeriodCovered); //表示対象期間
    $("#dateReferenceDate_Y, #dateReferenceDate_M, #dateReferenceDate_D").change(apReferenceDate.setWeekName);                                                                  //基準日
    
    <%'表示初期化処理 '%>
    asInitialize(false);

    // タイトル部
    // 現在時刻
    setInterval("asAddCurrentTime()", 1000)

    //入力方法押下時
    $("[name='lngInputMethod']").click(function(){
        asProcessingInputMethodClick($( this ).val());
    });
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'入力方法押下時の処理'%>
        asProcessingInputMethodClick(<% cwStr(P_CON_INPUT_METHOD_LOGISTICS_CENTER)%>);

        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#lngDisplayOrder_" + csLoadCookie("lngDisplayOrder", <% cwStr(aplngDisplayOrder) %>)).prop('checked', true);
    <%'表示制御 '%>
    apOrderingAssumedDate.setWeekName();    //発注想定日
    asChangeDisplayPeriodCovered();         //表示対象期間
    apReferenceDate.setWeekName();          //基準日
    asChangeIngredientsCodeShiteiMethod();  //食材コード指定方法
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdOrderEnteredSearch]").show();
        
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
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function afValidateInput(){
    var $xObj;
    var $xObj2;
    var xMethod;
    var mOrderingAssumedDate = moment(cfGetDateByKey("dateOrderingAssumedDate"), "YYYY/MM/DD");             <%'発注想定日'%>
    var mDisplayPeriodCoveredFrom = moment(cfGetDateByKey("dateDisplayPeriodCoveredFrom"), "YYYY/MM/DD");   <%'表示対象期間From'%>
    var mDisplayPeriodCoveredTo = moment($("#hidDisplayPeriodCoveredTo").val(), "YYYY/MM/DD");              <%'表示対象期間To'%>
    var mDisplayPeriodCoveredToBeforeTheDay = mDisplayPeriodCoveredTo.clone().add("days", -1);              <%'表示対象期間Toの前日'%>
    var mReferenceDate = moment(cfGetDateByKey("dateReferenceDate"), "YYYY/MM/DD");                         <%'基準日'%>
   
    <%'■■発注想定日■■'%>
    <%'日付妥当性チェック'%>
    if (!mOrderingAssumedDate.isValid()) {
        alert("日付の設定が誤っています");
        csFocus($("#dateOrderingAssumedDate_Y"));
        return false;
    }
    
    <%'期間チェック(表示対象期間From～表示対象期間To -1日 内の日付であること)'%>
    if (mOrderingAssumedDate.isBefore(mDisplayPeriodCoveredFrom) || mOrderingAssumedDate.isAfter(mDisplayPeriodCoveredToBeforeTheDay)) {
        alert('発注想定日は'+mDisplayPeriodCoveredFrom.format("YYYY/MM/DD")+'～'+mDisplayPeriodCoveredToBeforeTheDay.format("YYYY/MM/DD")+'の期間内で入力してください');
        csFocus($("#dateOrderingAssumedDate_Y"));
        return false;
    }

    <%'■■表示対象期間■■'%>
    <%'日付妥当性チェック'%>
    if (!mDisplayPeriodCoveredFrom.isValid()) {
        alert("日付の設定が誤っています");
        csFocus($("#dateDisplayPeriodCoveredFrom_Y"));
        return false;
    }

    <%'未来日チェック(対象期間終了日が発注想定日の2週間先以前であること(終了日<=発注想定日+2週間))'%>
    if (mOrderingAssumedDate.clone().add('weeks',2).isBefore(mDisplayPeriodCoveredTo)) {
        alert('発注入力可能な期間は最大2週間までです。\n日付の指定を確認してください(発注想定日、表示対象期間)');
        return false;
    }

    <%'■■基準日■■'%>
    <%'日付妥当性チェック'%>
    if (!mReferenceDate.isValid()) {
        alert("日付の設定が誤っています");
        csFocus($("#dateReferenceDate_Y"));
        return false;
    }

    <%'期間チェック(表示対象期間内の日付であること)'%>
    if (mReferenceDate.isBefore(mDisplayPeriodCoveredFrom) || mReferenceDate.isAfter(mDisplayPeriodCoveredTo)) {
        alert('基準日は表示対象期間内で入力してください');
        csFocus($("#dateReferenceDate_Y"));
        return false;
    }

    <%'■■物流センター名■■'%>
    if ($("#lngButsuryuCenter_thf420 option:selected").text()=="") {
        alert("物流センター名を選択してください");
        csFocus($("#lngButsuryuCenter_thf420"));
        return false;
    }

    <%'■■食材コード■■'%>
    <%'指定方法を取得'%>
    xMethod = $("#idIngredientsCodeShiteiMethod input[name=lngIngredientsCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strIngredientsCodeFrom");
        $xObj2 = $("#strIngredientsCodeTo");
        <%'SQLチェック'%>
        cfValidateSQL_jQueryObj($xObj);
        <%'食材コードチェック'%>
        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,'食材コードFrom',true)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            <%'食材コードチェック'%>
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,'食材コードTo',true)) {
                return false;
            }
            <%'大小チェック'%>
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() > $xObj2.val()) {
                    alert("コードの範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        $xObj = $("#strIngredientsCode");
        $xObj2 = $("#strIngredientsCodeTemp");
        cfValidateSQL_jQueryObj($xObj);
        cfConvertToHankaku_jQueryObj($xObj);
        <%'空白削除・配列に分解'%>
        var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
        xArray = _.filter(xArray, function(str) {return (str != "")});
        $xObj.val(xArray.join("\n"));
        for (var xIdx in xArray) {
            var xTempValue = xArray[xIdx].trim();
            if (xTempValue != "") {
                $xObj2.val(xTempValue);
                <%'食材コードチェック'%>
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,'食材コード',true)) {
                    $xObj.focus();
                    return false;
                }
            } else {
                xArray.splice(xIdx, 1);
            }
        }
        if (xArray.length > <% cwStr(P_CON_MAX_CODE_MULTIPLE) %>) {
            alert("<% cwStr(P_CON_MAX_CODE_MULTIPLE) %>件まで指定可能です");
            $xObj.focus();
            return false;
        }
        $xObj.val(xArray.join("\n"));
        break;
    }

    <%'■■食材名■■'%>
    $xObj = $("#strIngredientsName");
    <%'SQLチェック'%>
    cfValidateSQL_jQueryObj($xObj);
    <%'Byteチェック'%>
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }

    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
    //固定エリア位置調整
    asAdjustFixArea();
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}
<%'
'************************************************************************
'*  JS関数名    : asChangeIngredientsCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asChangeIngredientsCodeShiteiMethod() {
    var xIngredientsCodeShiteiMethod = $("#idIngredientsCodeShiteiMethod input[name=lngIngredientsCodeShiteiMethod]:checked").val();
    switch (xIngredientsCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strIngredientsCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strIngredientsCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strIngredientsCode").prop("disabled", true).addClass("txtDisabled");
        $("#idIngredientsCodeTextArea").hide();
        $("#idIngredientsCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strIngredientsCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strIngredientsCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strIngredientsCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idIngredientsCodeText").hide();
        $("#idIngredientsCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strIngredientsCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strIngredientsCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strIngredientsCode").prop("disabled", true).addClass("txtDisabled");
        $("#idIngredientsCodeTextArea").hide();
        $("#idIngredientsCodeText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeDisplayPeriodCovered
'*  機能概要    : 表示対象期間(From)と期間の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asChangeDisplayPeriodCovered() {
    apDisplayPeriodCoveredFrom.setWeekNameFunc();
    var xMoment = moment(cfGetDateByKey("dateDisplayPeriodCoveredFrom"), "YYYY/MM/DD");
    xMoment.add("weeks", $("#lngDisplayPeriodCoveredWeeks").val());
    xMoment.add("days", -1);

    if (xMoment.toString() === 'Invalid date') {
        <%' 表示対象期間Fromが無効な日付の場合は表示対象期間Toは非表示 '%>
        $("#idDisplayPeriodCoveredTo").text('');
    }else {
        $("#idDisplayPeriodCoveredTo").text('[' + xMoment.format("YYYY年MM月DD日(ddd)") + ']');
    }
    $("#hidDisplayPeriodCoveredTo").val(xMoment.format("YYYY/MM/DD"));
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vOrderEnteredSearchFlg：検索実行=0、発注入力済検索=1
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asMeisaiSearch(vOrderEnteredSearchFlg) {

    //未更新データが存在する場合、確認メッセージを表示
    if ($("#idNotUpdatedDataExistFlg").val() == 1) {
        if (!confirm("<% cwStr(MSG_COMF006) %>")) {
            return;
        }
        //未更新データ存在フラグを降ろす
        $('#idNotUpdatedDataExistFlg').val(0);
    }

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();

    <%'パラメータ追加 '%>
    xDataMap.lngButsuryuCenter_thf420_text = afAjaxSearch_EscapeSJIS($("#lngButsuryuCenter_thf420 option:selected").text());    <%'選択した物流センター名'%>
    xDataMap.lngOrderEnteredSearchFlg = vOrderEnteredSearchFlg;    <%'発注入力済検索フラグ'%>
    
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../thf420/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("lngCurrentPage");
            apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");

            apMeisaiParameter.addFormDefById("dateOrderingAssumedDate");        //発注想定日
            apMeisaiParameter.addFormDefById("dateDisplayPeriodCoveredFrom");   //表示対象期間(From)
            apMeisaiParameter.addFormDefById("hidDisplayPeriodCoveredTo");      //表示対象期間(To)
            apMeisaiParameter.addFormDefById("dateReferenceDate");              //基準日
            apMeisaiParameter.addFormDefById("lngInputMethod");                 //入力方法
            apMeisaiParameter.addFormDefById("lngButsuryuCenter_thf420_text");  //物流センター(Text)
            apMeisaiParameter.addFormDefById("lngDisplayOrder");                //表示順

            asConsoleLog("明細ParameterObjの初期化完了");

            //入力方法によって固定エリアのwidth、スクロールエリアのleftを調整する
            if ($("#lngInputMethod").val() == <% cwStr(P_CON_INPUT_METHOD_LOGISTICS_CENTER) %>) {
                $("#idFixArea").width(<% cwStr(P_CON_FIXED_WIDTH_INPUT_METHOD_LOGISTICS_CENTER) %>);
            }else {
                $("#idFixArea").width(<% cwStr(P_CON_FIXED_WIDTH_INPUT_METHOD_INGREDIENTS) %>);
            }
            $("#idScrollArea").offset({
                left: $("#idFixArea").width()+9
            });
            //食材情報用テーブルの幅調整
            $("#idIngredientsInformationTable").width($("#idFixArea").width()+$("#idScrollArea").width())

            //在庫移動入力レイヤ表示リンク押下時
            $(".DisplayStockMoveInputLayer").click(function(){
                asDisplayStockMoveInputLayer_click($(this));
            });

            //発注数テキストblur時処理
            $(".OrderCount_text").blur(function () {
                asOrderCount_blur($(this));
            });

            //画面スクロール時
            $(window).scroll(function(){
                //固定エリア位置調整
                asAdjustFixArea();
            });
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        case <% cwStr(P_CON_RESULT_CODE_ORDERINGASSUMEDDATE_CHECKERROR) %>:
            <%' 発注想定日チェックエラー '%>
            asShowMessage("<% Response.Write MSG_ERR058 %>");
            break;
        case <% cwStr(P_CON_RESULT_CODE_DEPARTMENTCOUNTNOTMULTIPLE_CHECKERROR) %>:
            <%' 複数部門チェックエラー '%>
            asShowMessage("<% Response.Write MSG_ERR059 %>");
            break;
        case <% cwStr(P_CON_RESULT_CODE_INGREDIENTSSETTING_CHECKERROR) %>:
            <%' 食材設定チェックエラー '%>
            $("#divMeisai").show();
            break;
        case <% cwStr(P_CON_ERROR_CODE_NODATA_DELIVERYDATA) %>:
            <%' 配送データ無し '%>
            asShowMessage('<% Response.Write Replace(MSG_INF006, "{0}", "仕入先関連マスタ") %>');
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asAdjustFixArea
'*  機能概要    : 固定エリアの位置調整
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asAdjustFixArea() {
    if ($("#idFixArea").size()) {
        $("#idFixArea").offset({
            left: $( window ).scrollLeft()+10
        });
    }
    if ($("#idIngredientsInformationTable").size()) {
        $("#idIngredientsInformationTable").offset({
            left: $( window ).scrollLeft()+10
        });

        //食材情報用テーブルの幅調整
        $("#idIngredientsInformationTable").width($("#idFixArea").width()+$("#idScrollArea").width()-$( window ).scrollLeft())
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
            break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../thf420/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asUpdate_Meisai() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asUpdate_Meisai"
        ,url        : "../thf420/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) {           // 正常系処理

            //エラー件数が1件以上の場合、エラー情報を表示
            var xbuf="";
            xbuf = json.strResultMessage;
            xbuf = xbuf + asShowUpdateError(json.strResultTableOverClosingTime,"<% Response.Write P_CON_UPDATEERROR_OVERCLOSINGTIME %>");
            xbuf = xbuf + asShowUpdateError(json.strResultTableOtherUserUpdate,"<% Response.Write P_CON_UPDATEERROR_OTHERUSERUPDATE %>");
            asShowMessage(xbuf);

            //未更新データ存在フラグを降ろす
            $('#idNotUpdatedDataExistFlg').val(0);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) {    // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) {                 // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%' ここまでがプロトタイプ、以降は独自に追加 '%>
<%
'************************************************************************
'*	JS関数名    : asAddCurrentTime
'*	機能概要    : 現在時刻を加算する
'*	引数        : 無し
'*	備考        : thf020から流用
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
var apCurrentTime   //現在時刻
apCurrentTime = new Date('<% cwStr(apstrCurrentTime) %>');
function asAddCurrentTime() {
    var xHours
    var xMinutes
    apCurrentTime.setSeconds(apCurrentTime.getSeconds()+1);

    //0埋め
    xHours = ('0' + apCurrentTime.getHours()).slice(-2);
    xMinutes = ('0' + apCurrentTime.getMinutes()).slice(-2);

    $(".GenzainoJikoku_Value").text(xHours + ':' + xMinutes);
}

<%
'************************************************************************
'*	JS関数名    : asProcessingInputMethodClick
'*	機能概要    : 入力方法押下時の処理
'*	引数        : vValue：P_CON_INPUT_METHOD_LOGISTICS_CENTER(物流センター単位)orP_CON_INPUT_METHOD_INGREDIENTS(食材単位)
'*	備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
%>
function asProcessingInputMethodClick(vValue) {
    if (vValue == <% cwStr(P_CON_INPUT_METHOD_LOGISTICS_CENTER) %>) {
        <%'物流センター単位の場合、物流センター名をシングルセレクトにする'%>
        $('#lngButsuryuCenter_thf420').prop('multiple',false);
        $('#lngButsuryuCenter_thf420').prop('size','1');

        <%' 物流センター単位の場合、"全ての物流センター"を表示しない '%>
        $('#lngButsuryuCenter_thf420_FlagNoSelect').val('0')
    }else{
        <%'食材単位の場合、物流センター名をマルチセレクトにする'%>
        $('#lngButsuryuCenter_thf420').prop('multiple',true);
        $('#lngButsuryuCenter_thf420').prop('size','5');
 
        <%'食材単位の場合、"全ての物流センター"を表示する '%>
        $('#lngButsuryuCenter_thf420_FlagNoSelect').val('1')
    }
    <%'物流センターセレクトをリロードする'%>
    cfLoadSelect_lngButsuryuCenter_thf420();
}

<%
'************************************************************************
'*	JS関数名    : asDisplayStockMoveInputLayer_click
'*	機能概要    : 在庫移動入力レイヤ表示リンク押下時の処理
'*	引数        : xObj：在庫移動入力レイヤ表示リンクオブジェクト
'*	備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
function asDisplayStockMoveInputLayer_click(xObj) {
    var xId = xObj.attr('id')                               //ID
    var xIdx_X = xId.substr(xId.lastIndexOf('_X') + 2,2);   //横インデックス
    var xIdx_Y = xId.substring(xId.lastIndexOf('_Y') + 2);  //縦インデックス

    <%'在庫移動入力レイヤに押下した食材の情報を表示する '%>
    var xMoment = moment(cfGetDateByKey("dateDisplayPeriodCoveredFrom"), "YYYY/MM/DD");
    xMoment.add("days", xIdx_X);
    $('#idMovingDay').text(xMoment.format("YYYY年MM月DD日(ddd)"));                                      <%'移動日 '%>
    $('#idLogisticsCenterName').text($('#idLogisticsCenterName_Y'+xIdx_Y).text());                      <%'物流センター名(移動元) '%>
    $('#idLayerLogisticsCenterName').val($('#idLogisticsCenterName_Y'+xIdx_Y).text());                  <%'物流センター名(移動元) '%>
    $('#idIngredientsCode').text($('#idIngredientsCode_Y'+xIdx_Y).val());                               <%'食材コード '%>
    $('#idIngredientsName').text($('#idIngredientsName_Y'+xIdx_Y).val());                               <%'食材名 '%>
    $('#idUnitPriceUnit').text($('#idUnitPriceUnit_Y'+xIdx_Y).val());                                   <%'単価単位 '%>
    $('#idOrderUnit').text($('#idOrderUnit_Y'+xIdx_Y).val());                                           <%'発注単位 '%>
    $('#idNumberOfOrderUnit').text($('#idNumberOfOrderUnit_Y'+xIdx_Y).val());                           <%'入数 '%>
    $('#idTheoryStockCount').text($('#idTheoryStockCount_X'+xIdx_X + '_Y' + xIdx_Y).text());            <%'理論在庫数 '%>
    $('#idTheoryStockCountBeforeInput').val($('#idTheoryStockCount_X'+xIdx_X + '_Y' + xIdx_Y).text());  <%'理論在庫数入力前 '%>
    $('#idTheoryStockCountUnit').text($('#idUnitPriceUnit_Y'+xIdx_Y).val());                            <%'理論在庫数の単価単位 '%>

    //更新処理用
    $('#idLayerLogisticsCenterSupplierCode').val($('#idLogisticsCenterSupplierCode_Y'+xIdx_Y).val());   <%'物流センター仕入先CD'%>
    $('#idLayerLogisticsCenterCode').val($('#idLogisticsCenter_Y'+xIdx_Y).val());                       <%'物流センターCD'%>
    $('#idLayerIngredientsCode').val($('#idIngredientsCode_Y'+xIdx_Y).val());                           <%'企業食材CD'%>
    $('#idLayerTargetDate').val(xMoment.format("YYYY/MM/DD"));                                          <%'対象年月日'%>
    $('#idLayerStoreCode').val($('#idStoreCode_Y'+xIdx_Y).val());                                       <%'店舗CD'%>
    $('#idLayerDepartmentCode').val($('#idDepartmentCode_Y'+xIdx_Y).val());                             <%'部門CD'%>
    $('#idLayerLinkIndex_X').val(xIdx_X);                                                               <%'クリックされたリンクのインデックス(横軸)'%>
    $('#idLayerLinkIndex_Y').val(xIdx_Y);                                                               <%'クリックされたリンクのインデックス(縦軸)'%>
    $('#idLayerLinkId').val(xId);                                                                       <%'クリックされたリンクのID'%>

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();

    <%'パラメータ追加 '%>
    xDataMap.KigyoCode                   = $('#idKigyoCode_Y'+xIdx_Y).val();                        <%'物流センターCD'%>
    xDataMap.LogisticsCenterCode         = $('#idLogisticsCenter_Y'+xIdx_Y).val();                  <%'物流センターCD'%>
    xDataMap.IngredientsCode             = $('#idIngredientsCode_Y'+xIdx_Y).val();                  <%'食材コード'%>
    xDataMap.SupplierCode                = $('#idSupplierCode_Y'+xIdx_Y).val();                     <%'仕入先CD'%>
    xDataMap.LogisticsCenterSupplierCode = $('#idLogisticsCenterSupplierCode_Y'+xIdx_Y).val();      <%'物流センター仕入先CD'%>
    xDataMap.MovingDay                   = xMoment.format("YYYY/MM/DD");                            <%'移動日'%>
    xDataMap.SelectedLogisticsCenterCode = $('#idSearchResultSelectedLogisticsCenterCode').val();   <%'選択物流センターCD'%>
    
    asDebugShowMap(xDataMap, "asDisplayStockMoveInputLayer_click")

    <%' 明細Divをクリア '%>
    //$("#divMeisai").html("");

    <%'■■■在庫移動入力レイヤ表示■■■ '%>
    $("#divMain_StockMoveInputLayer").show();           <%'メイン部分表示'%>
    $("#div_StockMoveInputLayer_UpdateResult").hide();  <%'更新結果部分非表示'%>
    asShowLayer("divStockMoveInputLayer");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divDestinationLogisticsCenter"
        ,name       : "asDisplayStockMoveInputLayer_click"
        ,url        : "../thf420/stockMoveInputLayer_ajaxDisplay.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) {           // 正常系処理
            switch ($("#hidStockMoveInputLayerAjaxDisplayResult").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    $("#divAjaxErrorMessage").html("");

                    <%' 明細部の単価単位を表示 '%>
                    $(".classUnitPriceUnit").text($('#idUnitPriceUnit').text());

                    <%'ParameterObj取得'%>
                    apStockMoveInputParameter = cfCreateParameterObj("frmStockMoveInput");
                    apStockMoveInputParameter.addFormDefById("dateDisplayPeriodCoveredFrom");
                    apStockMoveInputParameter.addFormDefById("hidDisplayPeriodCoveredTo");
                    apStockMoveInputParameter.addFormDefById("dateReferenceDate");

                    //移動数テキストblur時処理
                    $(".class_MoveCount").blur(function () {
                        asMoveCount_blur($(this));
                    });

                    //メモテキストblur時処理
                    $(".class_Memo").blur(function () {
                        asMemo_blur($(this));
                    });

                    <%' 更新ボタン押下時 '%>
                    $("#StockMoveInputLayerUpdateButton").click(function(){
                        if (!confirm(MSG_COMF003)) {
                            return;
                        }

                        <%' 更新ボタン押下時処理 '%>
                        asStockMoveInputUpdateButton_click();
                    });

                    break;
                case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                    <%' データ無し '%>
                    $("#divAjaxErrorMessage").html("<% Response.Write "入力可能な移動先がありませんでした。以下をご確認ください。<br>・検索条件の物流センター名の選択<br>・物流センター取扱商品マスタの設定" %>");
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    $("#divAjaxErrorMessage").html("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' エラー '%>
                    $("#divAjaxErrorMessage").html("<% Response.Write MSG_ERR057 %>");
                    asShowMessage("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) {    // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divDestinationLogisticsCenter").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) {                 // 共通後処理
            <%'ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*	JS関数名    : asMoveCount_blur
'*	機能概要    : 移動数blur時の処理
'*	引数        : xObj：移動数テキストオブジェクト
'*	備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asMoveCount_blur(xObj) {

    <%'入力チェックの実行 '%>
    <%'数値チェック(数値以外入力不可) '%>
    if (!cfValidateIsNumeric_jQueryObj(xObj)) {
        xObj.focus();
        return false;
    }

    <%'正数チェック(0未満の数量入力不可) '%>
    if (!cfValidateMinus_jQueryObj(xObj)) {
        xObj.focus();
        return false;
    }

    <%'桁数チェック(整数4桁、小数3桁以内であること) '%>
    if (!cfValidateIsNumeric2_jQueryObj(xObj,4,3)) {
        xObj.focus();
        return false;
    }

    <%'■■■入力値による表示の変更処理■■■ '%>
    <%'理論在庫数の表示変更 '%>
    //表示時の理論在庫数を初期値とする
    var xTheoryStockCount = Number($('#idTheoryStockCountBeforeInput').val());
    for (var i = 0; i < $('#idDestinationLogisticsCenterRecordCount').val(); i++) {
        //表示時の移動数を加算、入力した移動数を減算する事で差分を求める
        xTheoryStockCount = xTheoryStockCount + Number($('#idMoveCountBeforeInput_Y'+ ('0'+i).slice(-2)).val());
        xTheoryStockCount = xTheoryStockCount - Number($('#idMoveCount_Y'+ ('0'+i).slice(-2)).val());
    }
    $('#idTheoryStockCount').text(xTheoryStockCount);
}

<%
'************************************************************************
'*	JS関数名    : asMemo_blur
'*	機能概要    : メモblur時の処理
'*	引数        : xObj：メモテキストオブジェクト
'*	備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asMemo_blur(xObj) {
    var xId = xObj.attr('id')                               //ID
    var xIdx_Y = xId.substring(xId.lastIndexOf('_Y') + 2);  //縦インデックス

    <%'■■■入力後処理■■■ '%>
    <%'入力前の値から変更が無い場合は処理を抜ける '%>
    if ($(xObj).val() == $('#idMemoBeforeInput_Y' + xIdx_Y).val()) {
        return;
    }

    <%'入力チェックの実行 '%>
    <%'全角文字数チェック(50Byte以上入力不可) '%>
    if (!cfValidateZenkakuLength_jQueryObj(xObj,50)) {
        xObj.focus();
        return false;
    }

    <%'SQL文チェック(不正文字列が入力されていないか) '%>
    cfValidateSQL_jQueryObj(xObj)
}

<%
'************************************************************************
'*	JS関数名    : asStockMoveInputUpdateButton_click
'*	機能概要    : 在庫移動入力更新ボタン押下時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
function asStockMoveInputUpdateButton_click() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'移動元数量を求める '%>
    var SourceQuantity = 0;
    for (var i = 0; i < $('#idDestinationLogisticsCenterRecordCount').val(); i++) {
        SourceQuantity = SourceQuantity + Number($('#idMoveCount_Y'+ ('0'+i).slice(-2)).val());
    }

    <%'理論在庫数(入力前後の差)を求める '%>
    var xTheoryStockCountDifference = $('#idTheoryStockCount').text() - $('#idTheoryStockCountBeforeInput').val();

    <%'パラメータ取得 '%>
    var xDataMap = apStockMoveInputParameter.getDataMap();

    <%'パラメータ追加 '%>
    xDataMap.SourceQuantity             = SourceQuantity;               <%'移動元数量'%>
    xDataMap.TheoryStockCountDifference = xTheoryStockCountDifference;  <%'理論在庫数(入力前後の差)'%>
    xDataMap.KigyoCode                  = $("#idLayerKigyoCode").val(); <%'企業CD'%>
    
    asDebugShowMap(xDataMap, "asStockMoveInputUpdateButton_click")

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#div_StockMoveInputLayer_UpdateResult"
        ,name       : "asStockMoveInputUpdateButton_click"
        ,url        : "../thf420/StockMoveInputLayer_ajaxUpdate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) {           // 正常系処理
            <%'在庫移動入力レイヤメイン部分非表示'%>
            $("#divMain_StockMoveInputLayer").hide();

            <%'メイン画面明細部の再表示'%>
            asReflectStockMoveInput_Main();

            //再表示ボタン押下時
            $("#imgRedisplay_Layer").click(function(){
                asDisplayStockMoveInputLayer_click($('#'+$('#idLayerLinkId').val()));
            });

        }
        ,error      : function(responseText, textStatus, jqXHR) {           // Ajaxエラー時処理
            <%' ajaxエラー '%>
            $("#div_StockMoveInputLayer_UpdateResult").html("<% Response.Write MSG_ERR057 %>");
        }
        ,complete   : function(responseText, textStatus, jqXHR) {           // 共通後処理
            <%'更新結果部分表示'%>
            $("#div_StockMoveInputLayer_UpdateResult").show();

            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*	JS関数名    : asReflectStockMoveInput_Main
'*	機能概要    : メイン画面明細部の再表示
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asReflectStockMoveInput_Main() {
    if ($("#idReDisplayFlg").val() == 0) {
        //更新対象が無い場合は再表示しない
        return;
    }

    //反映対象のインデックスを取得
    var xIdx_X = $("#idLayerLinkIndex_X").val();
    var xIdx_Y = $("#idLayerLinkIndex_Y").val();

    //■■■移動元情報の反映■■■
    //伝なし移動数
    var xWithoutSlipMoveCount = $("#idSourceQuantity").val();                           //移動元移動数を取得
    $("#idWithoutSlipMoveCountImg_X"+ xIdx_X +"_Y"+ xIdx_Y).addClass('nodisp');         //画像を非表示
    $("#idWithoutSlipMoveCount_X"+ xIdx_X +"_Y"+ xIdx_Y).text(xWithoutSlipMoveCount);   //伝なし移動数をセット
    $("#idWithoutSlipMoveCount_X"+ xIdx_X +"_Y"+ xIdx_Y).removeClass('nodisp');         //伝なし移動数リンクを表示

    //理論在庫数
    asReflectStockMoveInput_Sub(xIdx_Y,6);

    //■■■移動先情報の反映■■■
    var xArrayDestinationLogisticsCenterCode = $("#idDestinationLogisticsCenterCodeCSV").val().split(",");  //更新対象の移動先物流センターCDを取得
    var xTempIdx_Y;
    var xMeisaiDisplayCount = $("#lngMeisaiDisplayCount").val();

    //明細部から食材CDと物流センターCDが一致する行を探す
    for(var i = 0; i<xArrayDestinationLogisticsCenterCode.length;i++){
        for (var j = 0; j < xMeisaiDisplayCount; j++) {
            xTempIdx_Y = ('0'+j).slice(-2);
            if (xArrayDestinationLogisticsCenterCode[i] == $('#idLogisticsCenter_Y' + xTempIdx_Y).val() && $('#idIngredientsCode_Y' + xIdx_Y).val() == $('#idIngredientsCode_Y' + xTempIdx_Y).val() ) {
                //入荷数
                asReflectStockMoveInput_Sub(xTempIdx_Y,2);

                //理論在庫数
                asReflectStockMoveInput_Sub(xTempIdx_Y,6);
                break;
            }
        }
    }    
}

<%'
'************************************************************************
'*  JS関数名    : asReflectStockMoveInput_Sub
'*  機能概要    : メイン画面明細部の再表示(ワークからajaxで取得)
'*  引数        : vIdx_Y:縦インデックス
'*  引数        : vDisplayDivision:表示区分
'*  備考        : 無し
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asReflectStockMoveInput_Sub(vIdx_Y,vDisplayDivision) {

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = apStockMoveInputParameter.getDataMap();

    <%'パラメータ追加 '%>
    xDataMap.LogisticsCenterCode    = $('#idLogisticsCenter_Y'+vIdx_Y).val();   <%'物流センターCD'%>
    xDataMap.IngredientsCode        = $('#idIngredientsCode_Y'+vIdx_Y).val();   <%'食材コード'%>
    xDataMap.Idx_Y                  = vIdx_Y;                                   <%'縦インデックス'%>
    xDataMap.DisplayDivision        = vDisplayDivision;                         <%'表示区分'%>

    asDebugShowMap(xDataMap, "asReflectStockMoveInput_Sub")

    var xSelector;
    switch (vDisplayDivision) {
        case 2:
            xSelector = "#idReceiveCount_Y" + vIdx_Y;
            break;
        case 6:
            xSelector = "#idTheoryStockCount_Y" + vIdx_Y;
            break;
    }

    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : xSelector
        ,name       : "asReflectStockMoveInput_Sub"
        ,url        : "../thf420/stockMoveInputLayer_ajaxReflectInput.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asReflectStockMoveInput_Sub_success
        ,error      : asReflectStockMoveInput_Sub_error
        ,complete   : asReflectStockMoveInput_Sub_complete
});
}
function asReflectStockMoveInput_Sub_success(responseText, textStatus, jqXHR) {
    switch ($("#hidReflectStockMoveInput_SubResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            break;
    }
}
function asReflectStockMoveInput_Sub_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asReflectStockMoveInput_Sub_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

    <%
    '************************************************************************
    '*	JS関数名    : asOrderCount_blur
    '*	機能概要    : 発注数blur時の処理
    '*	引数        : xObj：発注数テキストオブジェクト
    '*	備考        : 
    '*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
    '************************************************************************
    %>
    function asOrderCount_blur(xObj) {
        var xId = xObj.attr('id')                               //ID
        var xIdx_X = xId.substr(xId.lastIndexOf('_X') + 2,2);   //横インデックス
        var xIdx_Y = xId.substring(xId.lastIndexOf('_Y') + 2);  //縦インデックス

        <%'入力前処理 '%>

        <%'■■■入力後処理■■■ '%>
        <%'入力前の値から変更が無い場合は処理を抜ける '%>
        if ($(xObj).val() == $('#idOrderCountBeforeInput_X' + xIdx_X + '_Y' + xIdx_Y).val()) {
            return;
        }

        <%'入力チェックの実行 '%>
        <%'数値チェック(数値以外入力不可) '%>
        if (!cfValidateIsNumeric_jQueryObj(xObj)) {
            xObj.focus();
            return false;
        }

        <%'正数チェック(0未満の数量入力不可) '%>
        if (!cfValidateMinus_jQueryObj(xObj)) {
            xObj.focus();
            return false;
        }

        <%'発注単位換算チェック '%>
        <%'「入力の発注数／対象食材の入数」の結果が整数で割切れない場合、'%>
        <%'  結果の端数処理を行い割切れる値に変換して表示する（アラート表示）) '%>
        var xNumberOfOrderUnit = $('#idNumberOfOrderUnit_Y' + xIdx_Y).val();
        var xOrderCount = $(xObj).val();
        if (xOrderCount % xNumberOfOrderUnit != 0) {
            xOrderCount = Math.ceil(xOrderCount/xNumberOfOrderUnit) * xNumberOfOrderUnit;
            alert("入力値を単価単位に換算すると端数が発生するため\n発注数を 『 " + xOrderCount + " 』 に変換します。");
            $(xObj).val(xOrderCount);
        }

        <%'桁数チェック(整数7桁以内であること) '%>
        if (!cfValidateIsNumeric2_jQueryObj(xObj,7,0)) {
            xObj.focus();
            return false;
        }

        <%'金額チェック(納品日ごとの発注金額（発注数N*単価）が7桁以内であること) '%>
        var xUnitPrice = $('#idUnitPrice_Y' + xIdx_Y).val();
        var xPrice = $(xObj).val() * xUnitPrice;
        xPrice = Math.floor(xPrice)
        if (("" + xPrice).length > 7){
            alert('発注金額が既定値以上の桁数となります。\n' + xPrice + ' = 入力の発注数 × 単価（発注想定日時点）\n※目安金額');
            xObj.focus();
            return false;
        }

        <%'■■■ワーク更新(発注数)■■■ '%>
        asUpdateWork_OrderCount(xId,xIdx_X,xIdx_Y)
    }

    <%'
    '************************************************************************
    '*  JS関数名    : asUpdateWork_OrderCount
    '*  機能概要    : ワーク更新(発注数)
    '*  引数        : xID：発注数テキストのID
    '*  備考        : 無し
    '*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
    '*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
    '************************************************************************
    %>
    function asUpdateWork_OrderCount(vID,vIdx_X,vIdx_Y) {
        var xOrderCount = $('#' + vID).val();   <%'発注数'%>
        var xOrderCountDifference = xOrderCount - $('#idOrderCountBeforeInput_X' + vIdx_X + '_Y' + vIdx_Y).val();   <%'発注数(入力前後の差)'%>

        <%'パラメータ取得 '%>
        var xDataMap = apMeisaiParameter.getDataMap();

        <%'パラメータ追加 '%>
        xDataMap.KigyoCode              = $("#idKigyoCode_Y" + vIdx_Y).val();       <%'企業CD'%>
        xDataMap.OrderCount             = xOrderCount;                              <%'発注数'%>
        xDataMap.OrderCountIndex        = Number(vIdx_X);                           <%'発注数インデックス'%>
        xDataMap.StoreCode              = $('#idStoreCode_Y' + vIdx_Y).val();       <%'店舗CD'%>
        xDataMap.DepartmentCode         = $('#idDepartmentCode_Y' + vIdx_Y).val();  <%'部門CD'%>
        xDataMap.IngredientsCode        = $('#idIngredientsCode_Y' + vIdx_Y).val(); <%'食材CD'%>
        xDataMap.OrderCountDifference   = xOrderCountDifference;                    <%'発注数(入力前後の差)'%>
    
        asDebugShowMap(xDataMap, "asUpdateWork_OrderCount")

        <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asUpdateWork_OrderCount"
            ,url        : "../thf420/kensakuAjax_orderCount_onblur.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) {           // 正常系処理
                if (json.strResultMessage != "") {
                    //エラーメッセージを表示
                    asShowMessage(json.strResultMessage);
                }else {
                    //入力対象の納品日以降の理論在庫数と背景色の表示を変更
                    var xIdx_Start = Number(vIdx_X);
                    var xIdx_End = Number($('#idSearchResultDisplayPeriodCoveredDayCount').val())+1;
                    var xOrderCountBeforeInput;     //入力前発注数
                    var xTheoryStockCountObj;       //理論在庫数オブジェクト
                    var xTheoryStockCount;          //理論在庫数
                    for (var i = xIdx_Start; i < xIdx_End; i++) {
                        xOrderCountBeforeInput = Number($('#idOrderCountBeforeInput_X' + vIdx_X + '_Y' + vIdx_Y).val());
                        xTheoryStockCountObj = $('#idTheoryStockCount_X' + ('0'+i).slice(-2) + '_Y' + vIdx_Y);
                        xTheoryStockCount = Number(xTheoryStockCountObj.text());
                        xTheoryStockCount = xTheoryStockCount + Number(xOrderCount - xOrderCountBeforeInput);
                        xTheoryStockCountObj.text(xTheoryStockCount);

                        if ($('#idOrderRecommendationCount_Y' + vIdx_Y).val()!='') {
                            //発注勧告数が設定されている場合
                            if ($('#lngReferenceDateIndex').val() <= i) {
                                //基準日以降の場合
                                //'理論在庫数が発注勧告数を割っている場合、発注勧告用の背景色を設定する
                                if ( xTheoryStockCount < Number($('#idOrderRecommendationCount_Y' + vIdx_Y).val())) {
                                    xTheoryStockCountObj.parent().addClass("OrderRecommendation_BackgroundColor");
                                }else {
                                    xTheoryStockCountObj.parent().removeClass("OrderRecommendation_BackgroundColor");
                                }
                            }
                        }
                    }

                    //入力前の値用hiddenの値を更新
                    $('#idOrderCountBeforeInput_X' + vIdx_X + '_Y' + vIdx_Y).val(xOrderCount);

                    //未更新データ存在フラグを立てる
                    $('#idNotUpdatedDataExistFlg').val(1);
                }
            }
            ,error      : function(jqXHR, textStatus, errorThrown) {    // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write MSG_ERR057 %>");
                <%If agblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(jqXHR.responseText);
                <%End If%>
                }
            ,complete   : function(jqXHR, textStatus) {                 // 共通後処理
            }
        });
    }

<%'
'************************************************************************
'*  JS関数名    : asShowUpdateError
'*  機能概要    : 更新エラー内容を表示
'*  引数        : vResultTable : 更新エラー結果保持配列
'*              : vErrorType   : 1:締跨ぎエラー、2:他ユーザ更新エラー
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
%>
function asShowUpdateError(vResultTable,vErrorType) {
    var buf ="";
    //エラー件数が1件以上の場合、エラー情報を表示
    if (vResultTable.length > 0) {
        buf= "<br>";
        buf=buf + "<br>";
        if (vErrorType == "<% Response.Write P_CON_UPDATEERROR_OVERCLOSINGTIME %>") {
            buf=buf + "<% Response.Write MSG_ERR050 %>";
        }else {
            buf=buf + "<% Response.Write MSG_ERR052 %>";
        }
        buf=buf + "<table class='tbl_radius tbl_shadow tbl_border' align='center'>";
        buf=buf + "<tr>";
        buf=buf + "<td class='cell_header'>仕入先名</td>";
        buf=buf + "<td class='cell_header'>配送パターン</td>";
        buf=buf + "<td class='cell_header'>締時間</td>";
        buf=buf + "<td class='cell_header'>対象件数</td>";
        buf=buf + "</tr>";
        for(i = 0 ; i < vResultTable.length;i++)
        {
            buf=buf + "<tr>";
            buf=buf + "<td class='cell_field'>"+vResultTable[i][0]+"</td>";
            buf=buf + "<td class='cell_field'>"+vResultTable[i][1]+"</td>";
            buf=buf + "<td class='cell_field'>"+vResultTable[i][2]+"</td>";
            buf=buf + "<td class='cell_field'>"+vResultTable[i][3]+"</td>";
            buf=buf + "</tr>";
        }
        buf = buf+"</table>";
    }
    return buf;
}
// -->
</script>
<%
End Sub
%>
