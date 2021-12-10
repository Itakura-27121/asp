<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加） by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加） by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("strTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
    
    '反映元生産計画日/実績日カレンダーレイヤ用
%>
<!--#INCLUDE FILE="../../../food/tc/common/calender/tc_calender_js.asp"-->

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apRangeDateFrom;
var apModified;
var apReferDate;
var apReferCalender;
var apCaluculateTable;
var apSyncStatusTable = {};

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
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apRangeDateFrom = cfCreateDateObj("dateRangeDateFrom", "対象期間(From)");
    apRangeDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apRangeDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apRangeDateFrom.setWeekNameFunc = apRangeDateFrom.setWeekName;
    apRangeDateFrom.setWeekName = asChangeRangeDate;
    <%'DateObj取得'%>
    apReferDate = cfCreateDateObj("dateReferDate", "反映元日付");
    <%'TcCalenderObj取得'%>
    apReferCalender = cfGetTcCalenderObj(G_CON_TC_SEISAN_PLANED_ACTUAL);
    apReferCalender.strCalenderId  = "idSeisanPlanedActual";
    apReferCalender.intFcMode      = $("#idSelect_Common_Mode").val();
    apReferCalender.intTenpoKbn    = $("#idSelect_Common_TenpoKubun").val();
    apReferCalender.strKitenDay    = $("#idSelect_Common_KitenDay").val();
    apReferCalender.strKigyoId     = "idSelect_Common_LogonKigyoCd";
    apReferCalender.strTenpoId     = "hidTenpoCd";
    apReferCalender.strNameFrom    = "反映元とする金額";
    apReferCalender.strIdFromY     = "dateReferDate_Y";
    apReferCalender.strIdFromM     = "dateReferDate_M";
    apReferCalender.strIdFromD     = "dateReferDate_D";
    apReferCalender.callbackFrom1 = asReflectPlannedValue;
    apReferCalender.callbackFrom2 = asReflectActualValue;
    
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
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            if (apModified) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgRangeDateFrom_Calender":    <%' 『対象期間(From)』（カレンダー） '%>
            apRangeDateFrom.showCalendar();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgReferDate_Calender":    <%' 『反映元日付』（カレンダー） '%>
            var xMoment = moment($("#hidTargetDate").val(), "YYYY/MM/DD");
            apReferCalender.intMaxYearFrom = xMoment.year();
            apReferCalender.intMaxMonthFrom = xMoment.month() + 1;
            xMoment.add(-12, "months");
            apReferCalender.intMinYearFrom = xMoment.year();
            apReferCalender.intMinMonthFrom = xMoment.month() + 1;
            <%'レイヤ表示後一番左にスクロール '%>
            apReferCalender.showFrom();
            $(window).scrollLeft(0);
            break;
        case "imgReflectPlannedValue":    <%' 『計画値を反映』（ボタン） '%>
            asReflectPlannedValue();
            break;
        case "imgReflectActualValue":    <%' 『実績値を反映』（ボタン） '%>
            asReflectActualValue();
            break;
        case "imgBackToMeisai":    <%' 『戻る』（ボタン） '%>
            if (apModified) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            <%'ﾒﾆｭｰ別生産計画入力画面→店舗別日別明細画面'%>
            asBackToMeisai();
            break;
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'入力値の検証と待ち合わせ…後、更新実行'%>
            asValidateAndWait_MenuMeisai(true, asUpdate_Meisai);
            break;
        case "imgCmdDelete":    <%'『削除』（コマンド） '%>
            <%'削除実行 '%>
            asDelete_Meisai();
            break;
        case "imgShowRuikeiAndGenka":    <%' 『累計金額/原価表示』（ボタン） '%>
            asOpenPopupRuikeiLayer();
            break;
        case "imgShowBunruibetsuShukei":    <%' 『商品分類別集計表示』（ボタン） '%>
            asOpenPopupBunruiBetsuLayer();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    $(document).on("click", "#divResult_MeisaiSearch span.linkTargetDate", function() {
        var $td = $(this).parent();
        <%'ﾒﾆｭｰ別生産計画入力画面の表示'%>
        asMenuMeisaiSearch($td.find("input.hidTenpoCode").val(), $td.find("input.hidTargetDate").val());
    });
    
    <%'Enter遷移(持込み数)'%>
    $(document).on("keydown", "#tblMenuMeisai_Meisai input.txtMochikomiAmount", function(e) {
        if (cfIsKeyPressEnter(e)) {asOnEnterAmountText(this, "#tblMenuMeisai_Meisai input.txtMochikomiAmount");}
    });
    for (var xIdxTimeRange = 1; xIdxTimeRange <= 9; xIdxTimeRange++) {
        <%'Enter遷移(生産数)'%>
        $(document).on("keydown", "#tblMenuMeisai_Meisai input.txtSeisanAmount" + xIdxTimeRange, (function(vIdxTimeRange) {
            return function(e) {
                if (cfIsKeyPressEnter(e)) {asOnEnterAmountText(this, "#tblMenuMeisai_Meisai input.txtSeisanAmount" + vIdxTimeRange);}
            };
        })(xIdxTimeRange));
        <%'Enter遷移(鉄板数)'%>
        $(document).on("keydown", "#tblMenuMeisai_Meisai input.txtTeppanAmount" + xIdxTimeRange, (function(vIdxTimeRange) {
            return function(e) {
                if (cfIsKeyPressEnter(e)) {asOnEnterAmountText(this, "#tblMenuMeisai_Meisai input.txtTeppanAmount" + vIdxTimeRange);}
            };
        })(xIdxTimeRange));
    }
    <%'Enter遷移(持出し数)'%>
    $(document).on("keydown", "#tblMenuMeisai_Meisai input.txtMochidashiAmount", function(e) {
        if (cfIsKeyPressEnter(e)) {asOnEnterAmountText(this, "#tblMenuMeisai_Meisai input.txtMochidashiAmount");}
    });
    
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateRangeDateFrom_Y, #dateRangeDateFrom_M, #dateRangeDateFrom_D, #lngRangeDateDays", asChangeRangeDate);
    $(document).on("change", "#dateReferDate_Y, #dateReferDate_M, #dateReferDate_D", apReferDate.setWeekName);
    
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    <%'表示制御 '%>
    asChangeRangeDate();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        asToggleMenuHeaderLock(false);
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput(){
    
    <% If Not apblnIsTenpo Then %>
    <%'店舗名：必須チェック '%>
    var $xObj = $("#strTenpo");
    if ($xObj.val() == null) {
        alert("店舗を選択してください");
        csFocus($xObj);
        return false;
    }
    <% End If %>
    
    <%'対象期間：日付妥当性チェック '%>
    var $xFromY = $("#dateRangeDateFrom_Y");
    var $xFromM = $("#dateRangeDateFrom_M");
    var $xFromD = $("#dateRangeDateFrom_D");
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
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
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
    asAdjustMenuMeisaiLayout();
}
<%'
'************************************************************************
'*  JS関数名    : asToggleMenuHeaderLock
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面用のヘッダ固定のON/OFF処理
'*  引数        : vFlg：true:ヘッダ固定を有効にする(ﾒﾆｭｰ別生産計画入力画面)、false:ヘッダ固定を無効にする(その他画面)
'*  備考        : PCでのみ有効
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asToggleMenuHeaderLock(vFlg) {
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    if (vFlg) {
        <%'固定する'%>
        $("div.divCommand").removeClass("divCommandLock");
        $("div.divHeader, #divWrapKensaku, #idCommonMessageBlock, #divMenuMeisai_Head, #divMenuMeisai_TableHeader").addClass("menuHeaderLock");
        asAdjustMenuMeisaiLayout();
        <%'windowスクロールに合わせてテーブルヘッダも疑似スクロールさせる'%>
        $(window).scroll(function(){
            $("#divMenuMeisai_TableHeader").css("left", -$(window).scrollLeft()+10);
        });
    } else {
        <%'解除する'%>
        $("div.divCommand").addClass("divCommandLock");
        $("div.divHeader, #divWrapKensaku, #idCommonMessageBlock, #divMenuMeisai_Head, #divMenuMeisai_TableHeader").removeClass("menuHeaderLock");
        $("#divWrapKensaku").css("width", "auto");
        $(window).scroll(function(){
        });
    }
<%  End If %>
}
<%'
'************************************************************************
'*  JS関数名    : asAdjustMenuMeisaiLayout
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面のレイアウト調整処理
'*  引数        : 無し
'*  備考        : PCでのみ有効
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asAdjustMenuMeisaiLayout() {
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    if ($("#divMenuMeisai_Head").css("display") == "block") {
        <%'各ブロック要素の高さを元に、オフセット位置(cssのtop要素)を決定する'%>
        var xHeight = $("div.divHeader").outerHeight(true);
        if ($("#divKensaku").css("display") == "block") {
            xHeight += $("#divWrapKensaku").css("top", xHeight + "px").outerHeight(true);
        }
        if ($("#idCommonMessageBlock").css("display") == "block") {
            xHeight += $("#idCommonMessageBlock").css("top", xHeight + "px").outerHeight(true);
        }
        xHeight += $("#divMenuMeisai_Head").css("top", xHeight + "px").outerHeight(true);
        xHeight += $("#divMenuMeisai_TableHeader").css("top", xHeight + "px").outerHeight(true);
        <%'テーブル明細については、margin-topでオフセット'%>
        $("#tblMenuMeisai_Meisai").css("margin-top", (xHeight - 5) + "px");
        <%'スクロール時のテーブル明細が透けないように、幅を調整する'%>
        var xWidth = $("#tblMenuMeisai_Meisai").width();
        $("#divWrapKensaku, #divMenuMeisai_Head").css("width", xWidth + "px");
        $("#divMenuMeisai_TableHeader").css("width", (xWidth + 1) + "px");
    }
<%  End If %>
}
<%'
'************************************************************************
'*  JS関数名    : asChangeRangeDate
'*  機能概要    : 日付範囲(From)の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
    asMeisaiSearch_sub(function(){
        return apKensakuParameter.getDataMap()
    }, "asMeisaiSearch");
}
<%'
'************************************************************************
'*  JS関数名    : asBackToMeisai
'*  機能概要    : 店舗別日別明細画面に戻る(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asBackToMeisai() {
    asMeisaiSearch_sub(function(){
        return {
             strLogName                 : $("#strLogName").val()
            ,strTenpo                   : $("#hidTenpo").val()
            ,dateRangeDateFrom          : $("#hidRangeDateFrom").val()
            ,lngRangeDateDays           : $("#hidRangeDateDays").val()
            ,lngDisplayCount            : $("#hidDisplayCount").val()
            ,idSelect_Common_KitenDay   : $("#idSelect_Common_KitenDay").val()
            ,strWorkCreateDate          : $("#strWorkCreateDate").val()
            ,strSourceId                : "BackToMeisai"
        };
    }, "asBackToMeisai");
}
<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 更新実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asUpdate_Meisai() {
    if (!confirm(MSG_COMF003)) {
        afAjaxWaitHide();
        return;
    }
    
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%'更新実行'%>
    asMeisaiSearch_sub(function(){
        return {
             strLogName                 : $("#strLogName").val()
            ,strTenpo                   : $("#hidTenpo").val()
            ,dateRangeDateFrom          : $("#hidRangeDateFrom").val()
            ,lngRangeDateDays           : $("#hidRangeDateDays").val()
            ,lngDisplayCount            : $("#hidDisplayCount").val()
            ,idSelect_Common_KitenDay   : $("#idSelect_Common_KitenDay").val()
            ,strWorkCreateDate          : $("#strWorkCreateDate").val()
            ,lngTenpoCd                 : $("#hidTenpoCd").val()
            ,dateTargetDate             : $("#hidTargetDate").val()
            ,strMenuWorkCreateDate      : $("#hidMenuWorkCreateDate").val()
            ,strSourceId                : "Update"
        };
    }, "asUpdate_Meisai");
}
<%'
'************************************************************************
'*  JS関数名    : asDelete_Meisai
'*  機能概要    : 削除実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asDelete_Meisai() {
    if (!confirm(MSG_COMF004)) {
        afAjaxWaitHide();
        return;
    }
    
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%'削除実行'%>
    asMeisaiSearch_sub(function(){
        return {
             strLogName                 : $("#strLogName").val()
            ,strTenpo                   : $("#hidTenpo").val()
            ,dateRangeDateFrom          : $("#hidRangeDateFrom").val()
            ,lngRangeDateDays           : $("#hidRangeDateDays").val()
            ,lngDisplayCount            : $("#hidDisplayCount").val()
            ,idSelect_Common_KitenDay   : $("#idSelect_Common_KitenDay").val()
            ,strWorkCreateDate          : $("#strWorkCreateDate").val()
            ,lngTenpoCd                 : $("#hidTenpoCd").val()
            ,dateTargetDate             : $("#hidTargetDate").val()
            ,strMenuWorkCreateDate      : $("#hidMenuWorkCreateDate").val()
            ,strSourceId                : "Delete"
        };
    }, "asDelete_Meisai");
}
<%'
'* asMeisaiSearch系サブルーチン
%>
function asMeisaiSearch_sub(vGetDataMapFunc, vName) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("#divMenuMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = vGetDataMapFunc();
    asDebugShowMap(xDataMap, vName)
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    $("#divMenuMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : vName
        ,url        : "../tcf010/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    apModified = false;
    switch ($("#hidMeisaiSearchResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        var xMessage = $("#hidResultMessage").val();
        if (xMessage) {
            asShowMessage(xMessage);
        }
        <%'明細Divを表示 '%>
        $("#divMeisai").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("hidDisplayCount");
        apMeisaiParameter.addFormDefById("strSourceId");
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NO_DATA) %>");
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
    asToggleMenuHeaderLock(false);
}

<%'
'************************************************************************
'*  JS関数名    : asMenuMeisaiSearch
'*  機能概要    : ﾒﾆｭｰ別生産計画入力画面の表示(ajax)
'*  引数        : vTenpoCode  : 店舗CD
'*              : vTargetDate : 対象年月日
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asMenuMeisaiSearch(vTenpoCode, vTargetDate) {
    apModified = false;
    $("#divMeisai").hide();
    $("#divMenuMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngTenpoCd"] = vTenpoCode;
    xDataMap["dateTargetDate"] = vTargetDate;
    asDebugShowMap(xDataMap, "asMenuMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMenuMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMenuMeisai"
        ,name       : "asMenuMeisaiSearch"
        ,url        : "../tcf010/kensakuLoad_menu_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMenuMeisaiSearch_success
        ,error      : asMenuMeisaiSearch_error
        ,complete   : asMenuMeisaiSearch_complete
    });
}
function asMenuMeisaiSearch_success(responseText, textStatus, jqXHR) {
    <%'明細Divを表示 '%>
    $("#divMenuMeisai").show();
    switch ($("#hidMenuMeisaiSearchResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        <%'再計算用管理テーブル初期化'%>
        try {
            apCaluculateTable = $.parseJSON($("#idJsonArea_MenuMeisai").text());
        } catch (e) {
            <%' エラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            asAdjustMenuMeisaiLayout();
            break;
        }
        <%'同期状態管理テーブル初期化'%>
        apSyncStatusTable = {};
        <%'コマンドボタンを表示 '%>
        if ($("#hidEditable").val() === "1") {
            $("img[name=imgCmdUpdate]").show();
            if ($("#hidShowDeleteButton").val()) {
                $("img[name=imgCmdDelete]").show();
            }
        }
        asToggleMenuHeaderLock(true);
        apReferDate.setWeekName();
        break;
    case <% cwStr(P_CON_RESULT_CODE_REFER_DATA_NONE) %>:
        <%' 反映用の参照データ無し '%>
        asToggleMenuHeaderLock(true);
        apReferDate.setWeekName();
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_REFER_DATA_NONE) %>");
        asAdjustMenuMeisaiLayout();
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("入力可能なメニューがありません。");
        asAdjustMenuMeisaiLayout();
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
        asAdjustMenuMeisaiLayout();
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        asAdjustMenuMeisaiLayout();
        break;
    }
}
function asMenuMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    asAdjustMenuMeisaiLayout();
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMenuMeisai").html(responseText);
    $("#divMenuMeisai").show();
    <%End If%>
}
function asMenuMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化・スクロール位置リセット '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
    $(window).scrollTop(0);
    $(window).scrollLeft(0);
}

<%'
'************************************************************************
'*  JS関数名    : asOnFocusAmountText
'*  機能概要    : 数量入力テキストフィールドのフォーカス取得時の処理
'*  引数        : vRow : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asOnFocusAmountText(vRow) {
    $("#tblMenuMeisai_Meisai input.txtAmount_" + vRow).removeClass("hasError");
}

<%'
'************************************************************************
'*  JS関数名    : asOnEnterAmountText
'*  機能概要    : 数量入力テキストフィールドのEnter押下時の処理
'*  引数        : vObj      : イベント起動元テキストフィールド
'*              : vSelector : classセレクタ
'*  備考        : 
'*  更新履歴    : Rev 16.5.24  追加対応（Enter遷移追加） by 吉村
'************************************************************************
%>
function asOnEnterAmountText(vObj, vSelector) {
    var $inputText = $(vSelector);
    var $obj = $(vObj);
    var xNextIdx = $inputText.index(vObj) + 1;
    if (xNextIdx < $inputText.length) {
        $obj.blur();
        $inputText.eq(xNextIdx).focus().select();
    } else {
        var xSelector = vSelector;
        while (xSelector != null) {
            if (xSelector == "#tblMenuMeisai_Meisai input.txtMochikomiAmount") {
                xSelector = "#tblMenuMeisai_Meisai input.txtSeisanAmount1";
            } else if (xSelector.indexOf("#tblMenuMeisai_Meisai input.txtSeisanAmount") == 0) {
                var xIdxTimeRange = xSelector.substring("#tblMenuMeisai_Meisai input.txtSeisanAmount".length) - 0;
                xSelector = "#tblMenuMeisai_Meisai input.txtTeppanAmount" + xIdxTimeRange;
            } else if (xSelector.indexOf("#tblMenuMeisai_Meisai input.txtTeppanAmount") == 0) {
                var xIdxTimeRange = xSelector.substring("#tblMenuMeisai_Meisai input.txtTeppanAmount".length) - 0;
                if (xIdxTimeRange < 9) {
                    xSelector = "#tblMenuMeisai_Meisai input.txtSeisanAmount" + (1+xIdxTimeRange);
                } else {
                    xSelector = "#tblMenuMeisai_Meisai input.txtMochidashiAmount";
                }
            } else {
                xSelector = null;
                break;
            }
            if ($(xSelector).length > 0) {
                break;
            }
        }
        if (xSelector) {
            <%'一番上までスクロール'%>
            scrollTo(document.body.scrollLeft,0);
        }
        $obj.blur();
        if (xSelector) {
            $(xSelector).eq(0).focus().select();
        } else {
            $obj.focus();
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeMochikomiAmount
'*  機能概要    : 持込み数変更時の処理（フォーカスロスト・Enter押下）
'*  引数        : vRow : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
function asOnChangeMochikomiAmount(vRow) {
    var xColId = "MochikomiAmount";
    <%'入力チェック（数値チェック(4,0)、マイナスチェック）'%>
    var $xObj = $("#txtMochikomiAmount_" + vRow);
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
        $xObj.val("");
        return;
    }
    if (!cfValidateMinus_jQueryObj($xObj)) {
        $xObj.val("");
        return;
    }
    if (apCaluculateTable.arrRecords[vRow][xColId] === 0 && $xObj.val() === "") {
        <%'変更なし'%>
        return;
    }
    var xAmount = $xObj.val() - 0;
    <%'再計算'%>
    asCaluculateAmount(vRow, xColId, xAmount);
    <%'DBとの同期'%>
    asSyncDatabase(vRow, xColId, xAmount, "");
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeSeisanAmount
'*  機能概要    : 時間帯生産数変更時の処理（フォーカスロスト・Enter押下）
'*  引数        : vIdxTimeRange : 時間帯INDEX
'*              : vRow          : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
function asOnChangeSeisanAmount(vIdxTimeRange, vRow) {
    var xColId = "SeisanAmount" + vIdxTimeRange;
    <%'入力チェック（数値チェック(4,0)、マイナスチェック）'%>
    var $xObj = $("#txtSeisanAmount" + vIdxTimeRange + "_" + vRow);
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
        $xObj.val("");
        return;
    }
    if (!cfValidateMinus_jQueryObj($xObj)) {
        $xObj.val("");
        return;
    }
    if (apCaluculateTable.arrRecords[vRow][xColId] === 0 && $xObj.val() === "") {
        if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
            $("#tblMenuMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
        }
        <%'変更なし'%>
        return;
    }
    var xAmount = $xObj.val() - 0;
    <%'再計算'%>
    asCaluculateAmount(vRow, xColId, xAmount);
    <%'合計行がマイナスになったならエラー行扱い'%>
    if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
        $("#tblMenuMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
    }
    <%'DBとの同期'%>
    asSyncDatabase(vRow, xColId, xAmount, "");
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeTeppanAmount
'*  機能概要    : 時間帯鉄板数変更時の処理（フォーカスロスト・Enter押下）
'*  引数        : vIdxTimeRange : 時間帯INDEX
'*              : vRow          : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
function asOnChangeTeppanAmount(vIdxTimeRange, vRow) {
    var xColId = "TeppanAmount" + vIdxTimeRange;
    <%'入力チェック（数値チェック(3,0)、マイナスチェック）'%>
    var $xObj = $("#txtTeppanAmount" + vIdxTimeRange + "_" + vRow);
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0)) {
        $xObj.val("");
        return;
    }
    if (!cfValidateMinus_jQueryObj($xObj)) {
        $xObj.val("");
        return;
    }
    if (apCaluculateTable.arrRecords[vRow][xColId] === 0 && $xObj.val() === "") {
        <%'変更なし'%>
        return;
    }
    var xAmount = $xObj.val() - 0;
    <%'再計算'%>
    asCaluculateAmount(vRow, xColId, xAmount);
    <%'DBとの同期'%>
    asSyncDatabase(vRow, xColId, xAmount, "");
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeMochidashiAmount
'*  機能概要    : 持出し数変更時の処理（フォーカスロスト・Enter押下）
'*  引数        : vRow : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
function asOnChangeMochidashiAmount(vRow) {
    var xColId = "MochidashiAmount";
    <%'入力チェック（数値チェック(4,0)、マイナスチェック）'%>
    var $xObj = $("#txtMochidashiAmount_" + vRow);
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
        $xObj.val("");
        return;
    }
    if (!cfValidateMinus_jQueryObj($xObj)) {
        $xObj.val("");
        return;
    }
    if (apCaluculateTable.arrRecords[vRow][xColId] === 0 && $xObj.val() === "") {
        if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
            $("#tblMenuMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
        }
        <%'変更なし'%>
        return;
    }
    var xAmount = $xObj.val() - 0;
    <%'再計算'%>
    asCaluculateAmount(vRow, xColId, xAmount);
    <%'合計行がマイナスになったならエラー行扱い'%>
    if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
        $("#tblMenuMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
    }
    <%'DBとの同期'%>
    asSyncDatabase(vRow, xColId, xAmount, "");
}

<%'
'************************************************************************
'*  JS関数名    : asCaluculateAmount
'*  機能概要    : 再計算処理
'*  引数        : vRow      : 行INDEX
'*              : vColId    : 列識別名
'*              : vAmount   : 値
'*  備考        : apCaluculateTableの構造について。
'*              : {"lngRecordCount"           :画面表示行数
'*              : ,"arrRecords"               :行データ配列（内容は後述）
'*              : ,"MochikomiHidden"          :持込み数非表示分合計
'*              : ,"SeisanHidden1"            :時間帯1生産数非表示分合計
'*              :         :
'*              : ,"SeisanHidden9"            :時間帯9生産数非表示分合計
'*              : ,"TeppanHidden1"            :時間帯1鉄板数非表示分合計
'*              :         :
'*              : ,"TeppanHidden9"            :時間帯9鉄板数非表示分合計
'*              : ,"MochidashiHidden"         :持出し数非表示分合計
'*              : ,"SeisanTotalHidden"        :店内生産数非表示分合計
'*              : ,"TotalHidden"              :合計数非表示分合計
'*              : ,"Goukei_MochikomiAmount"   :持込み数合計
'*              : ,"Goukei_SeisanAmount1"     :時間帯1生産数合計
'*              :         :
'*              : ,"Goukei_SeisanAmount9"     :時間帯9生産数合計
'*              : ,"Goukei_TeppanAmount1"     :時間帯1鉄板数合計
'*              :         :
'*              : ,"Goukei_TeppanAmount9"     :時間帯9鉄板数合計
'*              : ,"Goukei_MochidashiAmount"  :持出し数合計
'*              : ,"Goukei_SeisanTotalAmount" :店内生産数合計
'*              : ,"Goukei_TotalAmount"       :合計数合計
'*              : }
'*              : "arrRecords"の配列中の行データについて。
'*              : {"MochikomiAmount"   :ﾒﾆｭｰ別持込み数（画面表示分）
'*              : ,"SeisanAmount1"     :ﾒﾆｭｰ別時間帯1生産数（画面表示分）
'*              :         :
'*              : ,"SeisanAmount9"     :ﾒﾆｭｰ別時間帯9生産数（画面表示分）
'*              : ,"TeppanAmount1"     :ﾒﾆｭｰ別時間帯1鉄板数（画面表示分）
'*              :         :
'*              : ,"TeppanAmount9"     :ﾒﾆｭｰ別時間帯9鉄板数（画面表示分）
'*              : ,"MochidashiAmount"  :ﾒﾆｭｰ別持出し数（画面表示分）
'*              : ,"SeisanTotalAmount" :ﾒﾆｭｰ別店内生産数（画面表示分）
'*              : ,"TotalAmount"       :ﾒﾆｭｰ別合計数（画面表示分）
'*              : }
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asCaluculateAmount(vRow, vColId, vAmount) {
    <%'更新値の設定'%>
    apCaluculateTable.arrRecords[vRow][vColId] = vAmount;
    <%'縦計(合計行)の再計算'%>
    var xGoukei = apCaluculateTable[vColId.replace("Amount", "Hidden")];
    for (var xRowIdx = 0; xRowIdx < apCaluculateTable.lngRecordCount; xRowIdx++) {
        xGoukei += apCaluculateTable.arrRecords[xRowIdx][vColId];
    }
    apCaluculateTable["Goukei_" + vColId] = xGoukei
    $("#idGoukei_" + vColId).text(xGoukei);
    if (vColId.lastIndexOf("TeppanAmount", 0) !== 0) {
        <%'店内生産数・合計数(横計)の再計算'%>
        var xRecord = apCaluculateTable.arrRecords[vRow];
        xRecord["SeisanTotalAmount"] = xRecord["SeisanAmount1"]
                                     + xRecord["SeisanAmount2"]
                                     + xRecord["SeisanAmount3"]
                                     + xRecord["SeisanAmount4"]
                                     + xRecord["SeisanAmount5"]
                                     + xRecord["SeisanAmount6"]
                                     + xRecord["SeisanAmount7"]
                                     + xRecord["SeisanAmount8"]
                                     + xRecord["SeisanAmount9"];
        xRecord["TotalAmount"] = xRecord["SeisanTotalAmount"] + xRecord["MochikomiAmount"] - xRecord["MochidashiAmount"];
        $("#idSeisanTotalAmount_" + vRow).text(xRecord["SeisanTotalAmount"]);
        $("#idTotalAmount_" + vRow).text(xRecord["TotalAmount"]);
        <%'店内生産数・合計数(合計行)の再計算'%>
        apCaluculateTable["Goukei_SeisanTotalAmount"] = apCaluculateTable["Goukei_SeisanAmount1"]
                                                      + apCaluculateTable["Goukei_SeisanAmount2"]
                                                      + apCaluculateTable["Goukei_SeisanAmount3"]
                                                      + apCaluculateTable["Goukei_SeisanAmount4"]
                                                      + apCaluculateTable["Goukei_SeisanAmount5"]
                                                      + apCaluculateTable["Goukei_SeisanAmount6"]
                                                      + apCaluculateTable["Goukei_SeisanAmount7"]
                                                      + apCaluculateTable["Goukei_SeisanAmount8"]
                                                      + apCaluculateTable["Goukei_SeisanAmount9"];
        apCaluculateTable["Goukei_TotalAmount"] = apCaluculateTable["Goukei_SeisanTotalAmount"] + apCaluculateTable["Goukei_MochikomiAmount"] - apCaluculateTable["Goukei_MochidashiAmount"];
        $("#idGoukei_SeisanTotalAmount").text(apCaluculateTable["Goukei_SeisanTotalAmount"]);
        $("#idGoukei_TotalAmount").text(apCaluculateTable["Goukei_TotalAmount"]);
        if (vColId === "MochikomiAmount" || vColId.lastIndexOf("SeisanAmount", 0) === 0) {
            <%'累計の再計算'%>
            var xRuikei = apCaluculateTable["Goukei_MochikomiAmount"];
            $("#idRuikei_MochikomiAmount").text(xRuikei);
            for (var xIdxTimeRange = 1; xIdxTimeRange <= 9; xIdxTimeRange++) {
                xRuikei += apCaluculateTable["Goukei_SeisanAmount" + xIdxTimeRange];
                $("#idRuikei_SeisanAmount" + xIdxTimeRange).text(xRuikei);
            }
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asSyncDatabase
'*  機能概要    : DBとの同期処理
'*  引数        : vRow      : 行INDEX
'*              : vColId    : 列識別名
'*              : vAmount   : 値
'*              : vRetryKey : リトライ時は識別用キー、そうでない場合は空文字
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asSyncDatabase(vRow, vColId, vAmount, vRetryKey) {
    apModified = true;
    var xMsec = (new Date()).getTime();
    var xSyncStatus = {
         isFinished         : false
        ,row                : vRow
        ,colId              : vColId
        ,msec               : xMsec
        ,retryKey           : vRetryKey
    };
    var xKey = vRow + "_" + vColId + "_" + xMsec;
    var xDataMap = {
         strLogName             : $("#strLogName").val()
        ,strMenuWorkCreateDate  : $("#hidMenuWorkCreateDate").val()
        ,strMenuCd              : $("#hidMenuMeisai_MenuCd_" + vRow).val()
        ,strColId               : vColId
        ,lngAmount              : vAmount
        ,strKey                 : xKey
    }
    asDebugShowMap(xDataMap, "asSyncDatabase");
    
    apSyncStatusTable[xKey] = xSyncStatus;
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asSyncDatabase"
        ,url        : "../tcf010/menu_meisai_ajax_sync.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            var xRetryKey = apSyncStatusTable[json.strKey].retryKey;
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'同期成功・同期管理TableからSyncStatusを削除'%>
                if (xRetryKey) {
                    delete apSyncStatusTable[xRetryKey];
                }
                delete apSyncStatusTable[json.strKey];
            } else {
                <%'同期失敗・未リトライならば１回リトライ'%>
                apSyncStatusTable[json.strKey].isFinished = true;
                if (xRetryKey) {
                    apSyncStatusTable[vType][xRetryKey].isFinished = true;
                } else {
                    asSyncDatabase(vRow, vColId, vAmount, json.strKey);
                }
            }
        }
        <%'固有のAjaxエラー処理・共通後処理は無し'%>
    });
}

<%
'************************************************************************
'*  JS関数名    : asValidateAndWait_MenuMeisai
'*  機能概要    : 入力値の検証と同期待ち合わせ(ﾒﾆｭｰ別生産計画入力画面)
'*  引数        : vValidateFlg   : 入力値検証要否
'*              : vFunction      : 待ち合わせ後に実行する処理
'*              : vErrorFunction : 待ち合わせの異常終了時に実行する処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asValidateAndWait_MenuMeisai(vValidateFlg, vFunction, vErrorFunction) {
    if (vValidateFlg) {
        <%'入力値の検証・合計がマイナスとなる入力はＮＧ'%>
        for (var xRowIdx = 0; xRowIdx < apCaluculateTable.lngRecordCount; xRowIdx++) {
            if (apCaluculateTable.arrRecords[xRowIdx]["TotalAmount"] < 0) {
                alert("合計がマイナスになる行があります。");
                csFocus($("#txtMochidashiAmount_" + xRowIdx));
                return;
            }
        }
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'同期待ち合わせの開始'%>
    var xValidateLimit = (new Date()).getTime() + <% cwStr(P_CON_SYNC_TIMEOUT) %>;
    asWaitSync_MenuMeisai(vFunction, vErrorFunction, xValidateLimit, false);
}
<%
'************************************************************************
'*  JS関数名    : asWaitSync_MenuMeisai
'*  機能概要    : 同期待ち合わせの処理(ﾒﾆｭｰ別生産計画入力画面)
'*  引数        : vFunction : 待ち合わせ後に実行する処理
'*              : vErrorFunction : 待ち合わせの異常終了時に実行する処理
'*              : vValidateLimit : 待ち合わせ限界Time値
'*              : vRetryDone     : リトライ発行済みの場合true
'*  備考        : apSyncStatusTableの構造について。
'*              : 初期状態は、空のオブジェクト。
'*              : 以下のオブジェクトが格納される。
'*              : キー：(行INDEX)_(列識別名)_(ミリ秒)
'*              : 値：以下のオブジェクト
'*              :     ・キー:isFinished、       値:(終了済みの場合true)
'*              :     ・キー:row、              値:(行INDEX)
'*              :     ・キー:colId、            値:(列識別名)
'*              :     ・キー:msec、             値:(ミリ秒)
'*              :     ・キー:retryKey、         値:(リトライの場合前回のキー)
'*              : 待ち合わせの異常終了時はafAjaxWaitHide()でajaxWait画面非表示化
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asWaitSync_MenuMeisai(vFunction, vErrorFunction, vValidateLimit, vRetryDone) {
    var xRetryDone = vRetryDone;
    var xResult = true;
    var xMsec = (new Date()).getTime();
    if (vRetryDone) {
        for (var xKey in apSyncStatusTable) {
            xResult = false;
            var xSyncStatus = apSyncStatusTable[xKey];
            if (xSyncStatus && xSyncStatus.retryKey && xSyncStatus.isFinished) {
                <%'リトライエラー'%>
                asConsoleLog("リトライエラー");
                asConsoleLog(apSyncStatusTable);
                if (vErrorFunction) {
                    vErrorFunction();
                } else {
                    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    asAdjustMenuMeisaiLayout();
                }
                <%'ajaxWait画面非表示化'%>
                afAjaxWaitHide();
                return;
            }
        }
    } else {
        var xRetryTargetTable = {};
        var xRetryFlag = false;
        for (var xKey in apSyncStatusTable) {
            var xSyncStatus = apSyncStatusTable[xKey];
            if (xSyncStatus) {
                xResult = false;
                if (xMsec - xSyncStatus.msec > <% cwStr(P_CON_UPDATE_SYNC_INTERVAL) %>) {
                    <%'リトライ対象'%>
                    var xAmount = $("#txt" + xSyncStatus.colId + "_" + xSyncStatus.row).val();
                    xRetryTargetTable[xSyncStatus.row + "_" + xSyncStatus.colId] = {row:xSyncStatus.row,colId:xSyncStatus.colId,amount:xAmount};
                    xRetryFlag = true;
                } else {
                    xRetryFlag = false;
                    break;
                }
            }
        }
        if (xRetryFlag) {
            <%'同期状態管理テーブル初期化'%>
            apSyncStatusTable = {};
            for (var xKey in xRetryTargetTable) {
                <%'リトライの同期処理発行'%>
                asSyncDatabase(xRetryTargetTable[xKey].row, xRetryTargetTable[xKey].colId, xRetryTargetTable[xKey].amount, "");
            }
            xRetryDone = true;
        }
    }
    if (xResult) {
        <%'待ち合わせＯＫ'%>
        vFunction();
    } else {
        if (xMsec < vValidateLimit) {
            <%'完了待ち合わせ'%>
            setTimeout(function(){asWaitSync_MenuMeisai(vFunction, vErrorFunction, vValidateLimit, xRetryDone);}, <% cwStr(P_CON_UPDATE_SYNC_INTERVAL) %>);
        } else {
            <%'タイムアウト'%>
            asConsoleLog("同期待ち合わせがタイムアウト");
            asConsoleLog(apSyncStatusTable);
            if (vErrorFunction) {
                vErrorFunction();
            } else {
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                asAdjustMenuMeisaiLayout();
            }
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MenuMeisai
'*  機能概要    : 明細再表示処理（ﾒﾆｭｰ別生産計画入力画面）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_MenuMeisai(vObj) {
    asValidateAndWait_MenuMeisai(true, function(){
        <%' 明細Div・コマンドボタンを非表示 '%>
        $("#divMenuMeisai").hide();
        $("img[name=imgCmdUpdate]").hide();
        $("img[name=imgCmdDelete]").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow()
        var xstrSourceId;
        var xlngCurrentPage;
        if (vObj != undefined) {
            xstrSourceId = vObj.id;
            switch (vObj.id) {
            case "imgPagePrev2_MenuMeisai": <%'先頭ページに戻る'%>
                xlngCurrentPage = 1;
                break;
            case "imgPagePrev_MenuMeisai":  <%'前ページに戻る'%>
                xlngCurrentPage = $("#lngCurrentPage").val() - 1;
                break;
            case "lngCurrentPage":          <%'指定ページへ移動'%>
                xlngCurrentPage = $("#lngCurrentPage").val() - 0;
                break;
            case "imgPageNext_MenuMeisai":  <%'次ページに進む'%>
                xlngCurrentPage = $("#lngCurrentPage").val() - 0 + 1;
                break;
            case "imgPageNext2_MenuMeisai": <%'最終ページに進む'%>
                xlngCurrentPage = $("#hidMaxPage").val() - 0;
                break;
            case "lngMeisaiDisplayCount":   <%'表示件数変更'%>
                xlngCurrentPage = 1;
                break;
            }
        }
        <%'パラメータ取得 '%>
        var xDataMap = {
             strLogName             : $("#strLogName").val()
            ,strWorkCreateDate      : $("#strWorkCreateDate").val()
            ,lngTenpoCd             : $("#hidTenpoCd").val()
            ,dateTargetDate         : $("#hidTargetDate").val()
            ,blnEditable            : $("#hidEditable").val()
            ,hidDisplayCount        : $("#lngMeisaiDisplayCount").val()
            ,strMenuWorkCreateDate  : $("#hidMenuWorkCreateDate").val()
            ,lngCurrentPage         : xlngCurrentPage
            ,strSourceId            : xstrSourceId
            ,strReferDate           : cfGetDateByKey("dateReferDate")
        };
        asDebugShowMap(xDataMap, "asReDisplay_MenuMeisai")
        <%' 明細の検索条件部以外をクリア '%>
        $("#divMenuMeisai_Result").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
             selector   : "#divMenuMeisai_Result"
            ,name       : "asReDisplay_MenuMeisai"
            ,url        : "../tcf010/kensakuLoad_menu_meisai.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : asMenuMeisaiSearch_success
            ,error      : asMenuMeisaiSearch_error
            ,complete   : asMenuMeisaiSearch_complete
        });
    });
}

<%'
'************************************************************************
'*  JS関数名    : asReflectPlannedValue
'*  機能概要    : 計画値を反映
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asReflectPlannedValue() {
    asReflectValueMain("asReflectPlannedValue");
}
<%'
'************************************************************************
'*  JS関数名    : asReflectActualValue
'*  機能概要    : 実績値を反映
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asReflectActualValue() {
    asReflectValueMain("asReflectActualValue");
}
<%'
'************************************************************************
'*  JS関数名    : asReflectValueMain
'*  機能概要    : 反映処理本体
'*  引数        : vName : "asReflectPlannedValue" or "asReflectActualValue"
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asReflectValueMain(vName) {
    <%'日付妥当性チェック '%>
    if (!cfValidateIsDate_jQueryObj($("#dateReferDate_Y"), $("#dateReferDate_M"), $("#dateReferDate_D"))) {
        return;
    }
    <%'範囲チェック '%>
    var xReferDate = cfGetDateByKey("dateReferDate");
    var xMoment = moment($("#hidTargetDate").val(), "YYYY/MM/DD");
    xMoment.add(-12, "months").date(1);
    if (xReferDate < xMoment.format("YYYY/MM/DD")) {
        alert("年月日は" + xMoment.format("YYYY年MM月DD日(ddd)") + "以降を指定してください");
        return;
    }
    xMoment = moment($("#hidTargetDate").val(), "YYYY/MM/DD");
    xMoment.add(-1, "days");
    if (xReferDate > xMoment.format("YYYY/MM/DD")) {
        alert("年月日は" + xMoment.format("YYYY年MM月DD日(ddd)") + "以前を指定してください");
        return;
    }
    
    apReferDate.setWeekName();
    if (!confirm(MSG_COMF010)) {
        return;
    }
    apModified = true;
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    asValidateAndWait_MenuMeisai(false, function(){
        <%'パラメータ取得 '%>
        var xDataMap = {
             strLogName             : $("#strLogName").val()
            ,strWorkCreateDate      : $("#strWorkCreateDate").val()
            ,lngTenpoCd             : $("#hidTenpoCd").val()
            ,dateTargetDate         : $("#hidTargetDate").val()
            ,hidDisplayCount        : $("#lngMeisaiDisplayCount").val()
            ,strMenuWorkCreateDate  : $("#hidMenuWorkCreateDate").val()
            ,lngCurrentPage         : 1
            ,strSourceId            : vName.substring(2)
            ,strReferDate           : xReferDate
        };
        asDebugShowMap(xDataMap, vName)
        <%' Ajax実行 '%>
        csAspitLoad({
             selector   : "#divMenuMeisai_Result"
            ,name       : vName
            ,url        : "../tcf010/kensakuLoad_menu_meisai.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : asMenuMeisaiSearch_success
            ,error      : asMenuMeisaiSearch_error
            ,complete   : asMenuMeisaiSearch_complete
        });
    });
    
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupRuikeiLayer
'*  機能概要    : 累計金額/原価表示レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupRuikeiLayer() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    asValidateAndWait_MenuMeisai(false, function(){
        <%'パラメータ取得 '%>
        var xDataMap = {
             strLogName                 : $("#strLogName").val()
            ,strMenuWorkCreateDate      : $("#hidMenuWorkCreateDate").val()
        };
        asDebugShowMap(xDataMap, "asOpenPopupRuikeiLayer")
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
             name       : "asOpenPopupRuikeiLayer"
            ,url        : "../tcf010/kensakuAjax_ruikeiLayer.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    $("#idRuikei_Kingaku").text(json.strKingaku);
                    $("#idRuikei_Genka").text(json.strGenka);
                    $("#idRuikei_GenkaRate").text(json.strGenkaRate);
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    $("#spanMessage_RuikeiLayer").text("<% Response.Write MSG_ERR001 %>");
                    $("#idMessageBlock_RuikeiLayer").show();
                    $("#divMain_Ruikei").hide();
                    break;
                default:
                    <%' エラー '%>
                    $("#spanMessage_RuikeiLayer").text("<% Response.Write MSG_ERR057 %>");
                    $("#idMessageBlock_RuikeiLayer").show();
                    $("#divMain_Ruikei").hide();
                    break;
                }
                <%'レイヤ表示後一番左にスクロール '%>
                asShowLayer("divRuikeiLayer");
                $(window).scrollLeft(0);
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                asAdjustMenuMeisaiLayout();
                <%If agblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(jqXHR.responseText);
                $("#divMeisai").show();
                <%End If%>
            }
            ,complete   : function(jqXHR, textStatus) { // 共通後処理
                <%'ajaxWait画面非表示化'%>
                afAjaxWaitHide();
            }
        });
    });
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupBunruiBetsuLayer
'*  機能概要    : 商品分類別表示レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupBunruiBetsuLayer() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    asValidateAndWait_MenuMeisai(false, function(){
        <%'パラメータ取得 '%>
        var xDataMap = {
             strLogName                 : $("#strLogName").val()
            ,strMenuWorkCreateDate      : $("#hidMenuWorkCreateDate").val()
        };
        <%' レイヤ明細Divをクリア '%>
        $("#divMain_BunruiBetsu").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
             selector   : "#divMain_BunruiBetsu"
            ,name       : "asOpenPopupBunruiBetsuLayer"
            ,url        : "../tcf010/kensakuLoad_bunruiBetsuLayer.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                <%'レイヤ表示後一番左にスクロール '%>
                asShowLayer("divBunruiBetsuLayer");
                $(window).scrollLeft(0);
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                asAdjustMenuMeisaiLayout();
                <%If agblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(jqXHR.responseText);
                $("#divMeisai").show();
                <%End If%>
            }
            ,complete   : function(jqXHR, textStatus) { // 共通後処理
                <%'ajaxWait画面非表示化'%>
                afAjaxWaitHide();
            }
        });
    });
}


// -->
</script>
<%
End Sub
%>
