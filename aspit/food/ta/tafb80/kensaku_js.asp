<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '企業セレクトを使用
    Call csIncludeKigyoKensakuSelectHeader_Param("lngKigyoKensaku", agblnDebugMode)
    Call csIncludeKigyoKensakuSearchHeader_Param(True, agblnDebugMode)

    Call csIncludeKigyoSelectHeader_Param("lngKigyo", agblnDebugMode)
    Call csIncludeKigyoSearchHeader_Param(True, agblnDebugMode)
    '店舗セレクト・検索レイヤを使用
    Call csIncludeTenpoKensakuSelectHeader_Param("lngTenpoKensaku", agblnDebugMode)
    Call csIncludeTenpoKensakuSearchHeader_Param(True, agblnDebugMode)

    Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
    Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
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
var apKakuninParameter;
var apFileDLParameter;
var apInsertParameter;
var apErrorDateFrom;
var apErrorDateTo;
var apRangeDateFrom;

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
    apKensakuParameter.addCookieDef("lngProcessStatus");
    apKensakuParameter.addCookieDef("lngOutputOrder");
    apMeisaiParameter = cfCreateParameterObj();
    apKakuninParameter = cfCreateParameterObj();
    apFileDLParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apErrorDateFrom = cfCreateDateObj("dateErrorDateFrom", "更新日付(From)");
    apErrorDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apErrorDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apErrorDateTo = cfCreateDateObj("dateErrorDateTo", "更新日付(To)");
    apErrorDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apErrorDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apRangeDateFrom = cfCreateDateObj("dateRangeDateFrom", "日付範囲(From)");
    apRangeDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apRangeDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apRangeDateFrom.setWeekNameFunc = apRangeDateFrom.setWeekName;
    apRangeDateFrom.setWeekName = asChangeRangeDate;
    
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
        case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'チェック状態チェック '%>
            if (afCheckBoxCheck()){
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }

            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgCmdCheck":    <%'『確認』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'チェック状態チェック '%>
            if (!afCheckBoxCheck()){
                alert('１件以上更新データを選択して下さい');
                break;
            }

            <%'検索実行 '%>
            asKakuninSearch();
            break;
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            if (!confirm(MSG_COMF003)) {
                break;
            }
            
            <%'明細更新実行 '%>
            asUpdate_Meisai();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgErrorDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
            apErrorDateFrom.showCalendar();
            break;
        case "imgErrorDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
            apErrorDateTo.showCalendar();
            break;
        case "imgRangeDateFrom_Calender":    <%' 『日付範囲(From)』（カレンダー） '%>
            apRangeDateFrom.showCalendar();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $(document).on("click", "#idCodeShiteiMethod input[name=lngCodeShiteiMethod]", asChangeCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateErrorDateFrom_Y, #dateErrorDateFrom_M, #dateErrorDateFrom_D", apErrorDateFrom.setWeekName);
    $(document).on("change", "#dateErrorDateTo_Y, #dateErrorDateTo_M, #dateErrorDateTo_D", apErrorDateTo.setWeekName);
    $(document).on("change", "#dateRangeDateFrom_Y, #dateRangeDateFrom_M, #dateRangeDateFrom_D, #lngRangeDateDays", asChangeRangeDate);
    
    <%'指定店舗セレクタ変更時処理'%>
    $(document).on("change", "#lngTenpo", function(){
        if ($("#hidRecordTenpoCode").val() != 0){
            $("#lngTenpo").val($("#hidRecordTenpoCode").val());
            $("#hidRecordTenpoCode").val(0);
        }
    });
    
    <%'表示初期化処理 '%>
    asInitialize(false);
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("input[name=lngProcessStatus]").val([csLoadCookie("lngProcessStatus", "<% cwStr(aplngProcessStatus) %>")]);
    $("input[name=lngOutputOrder]").val([csLoadCookie("lngOutputOrder", "<% cwStr(aplngOutputOrder) %>")]);
    <%'表示制御 '%>
    asChangeCodeShiteiMethod();
    apErrorDateFrom.setWeekName();
    apErrorDateTo.setWeekName();
    asChangeRangeDate();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdInsert]").show();
        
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function afValidateInput(){
    
    <%'コード：コードチェック・半角文字数チェック(32)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idCodeShiteiMethod input[name=lngCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strCodeFrom");
        $xObj2 = $("#strCodeTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 32)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateIsCode_jQueryObj($xObj2)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 32)) {
                return false;
            }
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
        $xObj = $("#strCode");
        $xObj2 = $("#strCodeTemp");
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
                if (!cfValidateIsCode_jQueryObj($xObj2)) {
                    $xObj.focus();
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 32)) {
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
    <%'更新日付：日付妥当性チェック・大小比較チェック・必須チェック・エラー発生日(From)の日付チェック '%>
    var $xFromY = $("#dateErrorDateFrom_Y");
    var $xFromM = $("#dateErrorDateFrom_M");
    var $xFromD = $("#dateErrorDateFrom_D");
    var $xToY = $("#dateErrorDateTo_Y");
    var $xToM = $("#dateErrorDateTo_M");
    var $xToD = $("#dateErrorDateTo_D");
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }else if (String($xFromY.val()) + String($xFromM.val()) + String($xFromD.val()) < <%cwStr(apPrevMonthDate)%>){
            //エラー発生日(From)は一カ月以内
            alert("エラー発生日開始日付は、1ヶ月以内で入力してください。");
            $xFromY.focus();
            return false;
        }
    }else{
        //エラー発生日(From)の必須チェック
        alert("エラー発生日開始日付を入力してください");
        if ($xFromY.val() == ""){
            $xFromY.focus();
        }else if($xFromM.val() == ""){
            $xFromM.focus();
        }else{
            $xFromD.focus();
        }
        return false;
    }
    if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
            return false;
        }
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
                return false;
            }
        }
    }
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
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
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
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
'*  JS関数名    : asChangeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asChangeCodeShiteiMethod() {
    var xCodeShiteiMethod = $("#idCodeShiteiMethod input[name=lngCodeShiteiMethod]:checked").val();
    switch (xCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strCode").prop("disabled", true).addClass("txtDisabled");
        $("#idCodeTextArea").hide();
        $("#idCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idCodeText").hide();
        $("#idCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strCode").prop("disabled", true).addClass("txtDisabled");
        $("#idCodeTextArea").hide();
        $("#idCodeText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeRangeDate
'*  機能概要    : 日付範囲(From)の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asChangeRangeDate() {
    apRangeDateFrom.setWeekNameFunc();
    var xMoment = moment(cfGetDateByKey("dateRangeDateFrom"), "YYYY/MM/DD");
    if (xMoment.isValid()) {
        var xDiff = $("#lngRangeDateDays").val() - 1;
        xMoment.add("days", xDiff);
        $("#idRangeDateTo").text(xMoment.format("YYYY年MM月DD日(ddd)"));
    } else {
        $("#idRangeDateTo").text("");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdCheck]").hide();
    $("img[name=imgCmdBackToPreURL]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tafb80/kensakuLoad_meisai.asp"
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
        $("img[name=imgCmdCheck]").show();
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
        apMeisaiParameter.addFormDefById("lngOutputOrder");
        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
            apMeisaiParameter.addFormDefById("lngCode_" + xIdx);
            apMeisaiParameter.addFormDefById("blnDeleteFlg_" + xIdx);
            apMeisaiParameter.addFormDefById("blnReFetchFlg_" + xIdx);
        }
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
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
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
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
        ,url        : "../tafb80/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asBack_MeisaiSearch
'*  機能概要    : 戻るボタン処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asBack_MeisaiSearch(vObj) {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdBackToPreURL]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strSourceId"] = vObj.name;
    xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asBack_MeisaiSearch"
        ,url        : "../tafb80/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}


<%'
'************************************************************************
'*  JS関数名    : asKakuninSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asKakuninSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdCheck]").hide();
    $("img[name=imgCmdBackToPreURL]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tafb80/kensakuLoad_Kakunin.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asKakuninSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asKakuninSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            $("img[name=imgCmdBackToPreURL]").show();            
            apKakuninParameter.initialize();
            apKakuninParameter.addFormDefById("strWorkCreateDate");

            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asUpdate_Meisai() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdBackToPreURL]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apKakuninParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asUpdate_Meisai"
        ,url        : "../tafb80/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asKigyoTenpoShitei
'*  機能概要    : 指定ボタン押下時処理
'*  引数        : vKigyoCD : 企業CD
'*              : vTenpoCD : 店舗CD
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asKigyoTenpoShitei(vKigyoCD, vTenpoCD, vProcessID, vIdx) {

    if (vKigyoCD != 0){
        $("#lngKigyo").val(vKigyoCD);
        $("#lngKigyo").trigger("change");
        if (vTenpoCD != 0){            
            $("#hidRecordTenpoCode").val(vTenpoCD);
        }
    }else{
        $("#lngKigyo").val(0);
        $("#lngTenpo").val(0);

    }
    $("#hidProcessID").val(vProcessID);
    $("#hidIdx").val(vIdx);

    asOpenPopupAssignLayer();
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupAssignLayer
'*  機能概要    : 指定レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
var apResultAssignLayer;
function asOpenPopupAssignLayer() {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_Assign").hide();
    $("#lngTenpo").prop("disabled",true);
    $("#idTenpoSearch").prop("disabled",true);
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupAssignLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMeisai_Assign").html("");
    <%' Ajax実行 '%>
    asInitialize_Assign(false);
    cfOpenPopup("divAssignLayer", 30, 30);
    afAjaxWaitHide();

}

<%'
'************************************************************************
'*  JS関数名    : asTempSave
'*  機能概要    : 一時保存ボタン処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asTempSave() {

    var $xKigyo;
    var $xTenpo;
    $xKigyo = $("#lngKigyo");

    if ($xKigyo.val() == void 0 || $xKigyo.val() == 0){
        alert(cfReplaceMessage(MSG_ERR001, "企業名"));
        return;
    }
    $xTenpo = $("#lngTenpo");
    if ($xTenpo.val() == void 0 || $xTenpo.val() == 0){
        alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
        return;
    }
    
    var $xProcessID;
    $xProcessID = $("#hidProcessID");
    var $xIdx;
    $xIdx = $("#hidIdx");
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayKigyo"] = $xKigyo.val();
    xDataMap["lngDisplayTenpo"] = $xTenpo.val();
    xDataMap["strProcessID"] = $xProcessID.val();
    xDataMap["lngIdx"] = $xIdx.val();
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asTempSave"
        ,url        : "../tafb80/kensakuAjax_TempSave.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    $("#imgCloser").trigger("click");
                    $("#blnReFetchFlg_"+json.lngIdx).prop("checked", true);
                    $("#lngCurrentPage").trigger("change");
                    break;
                default :
                    $("#divMain_Assign").hide();
                    asShowMessage_Assign(json.strResultMessage);
                    break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Assign("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Assign
'*  機能概要    : 指定レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asInitialize_Assign(vResetFlg) {
    <%'表示制御'%>
    $("#divMain_Assign").show();
    $("#spanMessage_Assign").html("");
    $("#idMessageBlock_Assign").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asFileDownload
'*  機能概要    : ﾌｧｲﾙﾀﾞｳﾝﾛｰﾄﾞ処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asFileDownload(vID, vWorkCreateDate) {
    
    $("#hidDownload_ID").val(vID);
    $("#hidDownload_WorkCreateDate").val(vWorkCreateDate);

    <%' パラメータ取得 '%>
    var xDataMap = apFileDLParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    xDataMap["strID"] = vID;
    xDataMap["strWorkCreateDate"] = vWorkCreateDate;

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asFileDownload"
        ,url        : "../tafb80/kensakuAjax_downloadFileCheck.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    frmDownload.submit();
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                    <%' データ無し '%>
                    asShowMessage("<% Response.Write P_CON_MSG_NO_FILE %>");
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });

    
}

<%'
'************************************************************************
'*  JS関数名    : asCheckProcess
'*  機能概要    : チェック時の処理
'*  引数        : vIdx            : チェックボックス
'*              : vCheckboxMode   1: 再取込 2:削除
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asCheckProcess(vIdx, vCheckboxMode) {

    if (vCheckboxMode == 1){
        if ($("#blnReFetchFlg_"+vIdx).is(':checked')){
            $("#blnDeleteFlg_"+vIdx).prop("disabled",true);
        }else{
            $("#blnDeleteFlg_"+vIdx).prop("disabled",false);
        }
    }else{        
        if ($("#blnDeleteFlg_"+vIdx).is(':checked')){
            $("#blnReFetchFlg_"+vIdx).prop("disabled",true);
        }else{
            $("#blnReFetchFlg_"+vIdx).prop("disabled",false);
        }
    }

}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Assign
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Assign(vMessage) {
    $("#spanMessage_Assign").html(vMessage);
    $("#idMessageBlock_Assign").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asCheckBoxCheck
'*  機能概要    : チェック状態をチェックする
'*  引数        : なし
'*  戻り値      : True:チェックあり、False:チェックなし
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
function afCheckBoxCheck() {
    if ($("#hidCheckFlg").val() == 1 || $("input[name=blnReFetchFlg]:checked").val() == 1 || $("input[name=blnDeleteFlg]:checked").val() == 1){
        return true;
    }else{
        return false;
    }

}

// -->
</script>
<%
End Sub
%>
