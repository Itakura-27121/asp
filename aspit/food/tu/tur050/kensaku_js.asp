<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 16.12.7  店舗セレクト用絞込みボタンをなくすなどの改修対応 by 吉村
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 17.10.31 【保守対応】店舗小計表示選択時のみ部門小計表示選択可能に対応（help-1566） by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.9.19 V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'*              : Rev 24.11.15 V2A9-1056 売掛照合と買掛照合のPHP化対応（s-1333） by 高柳
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'*              : Rev 25.6.19  V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303）-テストリリース後対応 by 山下
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 17.10.31 【保守対応】店舗小計表示選択時のみ部門小計表示選択可能に対応（help-1566） by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.9.19 V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'*              : Rev 24.11.15 V2A9-1056 売掛照合と買掛照合のPHP化対応（s-1333） by 高柳
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'*              : Rev 25.6.19  V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303）-テストリリース後対応 by 山下
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not apblnIsChoai Then
        '営業所セレクト・検索レイヤを使用
        Call csIncludeEigyoshoSelectHeader_Shiiresaki("lngEigyosho", agblnDebugMode)
        Call csIncludeEigyoshoSearchHeader_Shiiresaki(True, agblnDebugMode)
    End If
    '企業セレクト・検索レイヤを使用
    Call csIncludeKigyoSelectHeader_Shiiresaki("lngKigyo", agblnDebugMode)
    Call csIncludeKigyoSearchHeader_Shiiresaki(True, agblnDebugMode)
    '店舗セレクト・検索レイヤを使用
    Call csIncludeTenpo_tur050_SelectHeader_Shiiresaki("lngTenpo", agblnDebugMode)
    Call csIncludeTenpo_tur050_SearchHeader_Shiiresaki(True, agblnDebugMode)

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
var apDateFrom;
var apDateTo;
<%'編集フラグ'%>
var apblnModified;
<%'帳合仕入先か否か'%>
const isChoai = <%= cfIIf(apblnIsChoai, 1, 0)%>;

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
    apKensakuParameter.addCookieDef("lngTaishoDateMethod");
    apKensakuParameter.addCookieDef("lngKaiPage");
    apKensakuParameter.addCookieDef("lngGokeiSum");
    apKensakuParameter.addCookieDef("lngMeisaiDetail");
    apKensakuParameter.addCookieDef("lngKingakuDisp");
 
    apKensakuParameter.addCookieDef("blnIsTenpoShokei");
    apKensakuParameter.addCookieDef("blnIsBumonShokei");
    apKensakuParameter.addCookieDef("blnIsEigyousyoShokei");
    apKensakuParameter.addCookieDef("blnIsKamokuShokei");
    apKensakuParameter.addCookieDef("blnIsDenpyoShokei");

    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apDateFrom = cfCreateDateObj("dateDateFrom", "対象日(From)");
    apDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apDateTo = cfCreateDateObj("dateDateTo", "対象日(To)");
    apDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";

    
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
                
            apblnModified = false;

            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();

            <%'検索実行 '%>
            asMeisaiSearch();
            break;

        case "imgOutPDF":    <%' 『選択データ出力』（ボタン） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力値を検証する '%>
            if (!afValidateInput_MeisaiSearch()) {
                break;
             }

            <%'選択データ出力処理 '%>
            asInsertPdfData();

            break;

        case "imgCmdRireki":    <%' 『出力履歴』（ボタン） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'出力履歴表示 '%>
            asOpenLayerPreviewHistory(0);
            break;

        case "imgCmdUrikake":    <%' 『売掛照合』（ボタン） '%>
            let xUrl
            xUrl="<%=LOAD_MAPPATH_2%>/food/urikake/tuf010";
            if(isChoai){
                xUrl=xUrl+"?isChoai=1";
            }
            location.href=xUrl
            break;

        case "imgCmdTorihikiSettingMaster":    <%' 『取引設定マスタ』（ボタン） '%>
            location.href="../../../food/tm_order/tmfd90/default.asp";
            break;

        case "imgKaikakejime":  <%' 『買掛締状況一覧』（ボタン） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            //マルチセレクトの未選択チェック（企業）
            if ($("#lngKigyo").val() == null) {
                alert("企業を一つ以上選択してください。");
                csFocus($("#lngKigyo"));
                break;
            }
                        
            <%'レイヤ表示 '%>
            asOpenPopupKaikakejimeLayer();
            break;

        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgDateFrom_Calender":  <%' 『対象日(From)』（カレンダー） '%>
            apDateFrom.showCalendar();
            break;
        case "imgDateTo_Calender":    <%' 『対象日(To)』（カレンダー） '%>
            apDateTo.showCalendar();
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
    <%'店舗セレクトボックス待ち合わせ用'%>
    csPreLoadSelect_lngTenpo = function(){
        $("#imgAjaxWait").css("opacity", 0.0);
        $("#idAjaxWaitBlock").css("opacity", 0.0);
        afAjaxWaitShow();
        setTimeout(function() {
            if ($("#imgAjaxWait").css("display") != "none") {
                $("#imgAjaxWait").css("opacity", 1.0);
                $("#idAjaxWaitBlock").css("opacity", 0.4);
            }
        }, 300);
    };
    csPostLoadSelect_lngTenpo = function(status){
        $("#imgAjaxWait").css("opacity", 1.0);
        $("#idAjaxWaitBlock").css("opacity", 0.4);
        afAjaxWaitHide();
    };

    <%'消費税計算区分 '%>
    $(document).on("click", "input[name=lngTaxRateCalculateKubun]", asChangeTaxRateCalculateKubun);

    <%'対象日・指定方法 '%>
    $(document).on("click", "#idTaishoDateMethod input[name=lngTaishoDateMethod]", asChangeTaishoDateMethod);

    <%'改ページ単位 '%>
    $(document).on("click", "#idKaipage input[name=lngKaiPage]", asChangeDisable);

    <%'合計金額 '%>
    $(document).on("click", "#idGokeiSum input[name=lngGokeiSum]", asChangeDisable);

    <%'明細出力内容 '%>
    $(document).on("click", "#idMeisaiDetail input[name=lngMeisaiDetail]", asChangeDisable);

    <%'小計表示  '%>
    $(document).on("click", "#idShokei input[name=blnIsShokei]", asChangeDisable);

    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateDateFrom_Y, #dateDateFrom_M, #dateDateFrom_D", apDateFrom.setWeekName);
    $(document).on("change", "#dateDateTo_Y, #dateDateTo_M, #dateDateTo_D", apDateTo.setWeekName);
    
    <%
    '---------------------------------------------------'
    ' ページ移動時確認関数の上書き                      '
    '---------------------------------------------------'
    %>

    var xProcName;
    <%If aplngMenuPhase = P_CON_MENU_URIKAKE Then %>
        xProcName = "売掛元帳"
    <%Else %>
        xProcName = "請求書"
    <%End If%>

    cfConfirmForPageClosing = function() {
        if (apblnModified) {
            if (!confirm(MSG_COMF001.replace("{0}", xProcName))) {
                return false;
            }
        }
        return true;
    };
    
    <%
    '---------------------------------------------------'
    ' 編集フラグの有効可                                '
    '---------------------------------------------------'
    %>
    $(document).on("change", "#divResult_MeisaiSearch input, #divResult_MeisaiSearch select", function(){
        apblnModified = true;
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#lngTaishoDateMethod_" + csLoadCookie("lngTaishoDateMethod", <% cwStr(aplngTaishoDateMethod) %>)).prop("checked",true);
    $("#lngKaiPage_" + csLoadCookie("lngKaiPage", <% cwStr(aplngKaiPageTani) %>)).prop("checked",true);
    $("#lngGokeiSum_" + csLoadCookie("lngGokeiSum", <% cwStr(aplngGokeiSum) %>)).prop("checked",true);
    $("#lngMeisaiDetail_" + csLoadCookie("lngMeisaiDetail", <% cwStr(aplngMeisaiDetail) %>)).prop("checked",true);
    $("#lngKingakuDisp_" + csLoadCookie("lngKingakuDisp", <% cwStr(aplngKingakuDisp) %>)).prop("checked",true);

    $("#blnIsTenpoShokei").prop("checked", (csLoadCookie("blnIsTenpoShokei", <% cwStr(cfIIf(apblnIsTenpoShokei, "1", "0")) %>) == "1"));
    $("#blnIsBumonShokei").prop("checked", (csLoadCookie("blnIsBumonShokei", <% cwStr(cfIIf(apblnIsBumonShokei, "1", "0")) %>) == "1"));
    $("#blnIsEigyousyoShokei").prop("checked", (csLoadCookie("blnIsEigyousyoShokei", <% cwStr(cfIIf(apblnIsEigyousyoShokei, "1", "0")) %>) == "1"));
    $("#blnIsKamokuShokei").prop("checked", (csLoadCookie("blnIsKamokuShokei", <% cwStr(cfIIf(apblnIsKamokuShokei, "1", "0")) %>) == "1"));
    $("#blnIsDenpyoShokei").prop("checked", (csLoadCookie("blnIsDenpyoShokei", <% cwStr(cfIIf(apblnIsDenpyoShokei, "1", "0")) %>) == "1"));

    <%'表示制御 '%>
    asChangeTaishoDateMethod();
    apDateFrom.setWeekName();
    apDateTo.setWeekName();
    asChangeDisable();

    <%If aplngMenuPhase = P_CON_MENU_URIKAKE Then%>
        $("#lblIsKamokuShokei").hide();
        $("#blnIsKamokuShokei").hide();
    <%Else%>
        $("#lblIsKamokuShokei").show();
        $("#blnIsKamokuShokei").show();
    <%End If%>

    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdInsert]").show();

        $("img[name=imgCmdRireki]").show();
        $("img[name=imgCmdUrikake]").show();
        $("img[name=imgCmdTorihikiSettingMaster]").show();

        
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
function afValidateInput(){
    
    //マルチセレクトの未選択チェック（企業・店舗）
    $xObj = $("#lngKigyo");
    if ($("#lngKigyo").val() == null) {
        alert("企業を一つ以上選択してください。");
        csFocus($xObj);
        return false;
    }

    $xObj = $("#lngTenpo");
    if ($("#lngTenpo").val() == null) {
        alert("店舗を一つ以上選択してください。");
        csFocus($xObj);
        return false;
    }

    if ($("#idTaishoDateMethod input[name=lngTaishoDateMethod]:checked").val() =="<% cwStr(P_CON_TAISHO_HANI) %>") {
        <%'更新日付：日付妥当性チェック・大小比較チェック '%>
        var $xFromY = $("#dateDateFrom_Y");
        var $xFromM = $("#dateDateFrom_M");
        var $xFromD = $("#dateDateFrom_D");
        var $xToY = $("#dateDateTo_Y");
        var $xToM = $("#dateDateTo_M");
        var $xToD = $("#dateDateTo_D");
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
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
    }

    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
'*  JS関数名    : asChangeTaishoDateMethod
'*  機能概要    : 対象日・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
function asChangeTaishoDateMethod() {
    var xTaishoDateShiteiMethod = $("#idTaishoDateMethod input[name=lngTaishoDateMethod]:checked").val();
    switch (xTaishoDateShiteiMethod) {
        case "<% cwStr(P_CON_TAISHO_GETSUDO) %>":
            //月度指定
            $("#idTaishoDateHani").hide();
            $("#idTaishoDateGetsudo").show();
            break;
        case "<% cwStr(P_CON_TAISHO_HANI) %>":
            //範囲指定
            $("#idTaishoDateGetsudo").hide();
            $("#idTaishoDateHani").show();
            break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeDisable
'*  機能概要    : Disable処理総括
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 17.10.31 【保守対応】店舗小計表示選択時のみ部門小計表示選択可能に対応（help-1566） by 力久
'************************************************************************
%>
function asChangeDisable() {

    <%'上位のものから順番に'%>
    
    asChangeGokeiSum();                  <%'合計金額欄'%>
                                         
    asChangeKaipage();                   <%'改ページ単位'%>
                                         
    asChangeMeisaiDetail();              <%'明細出力内容'%>
                                         
    asChangeShoukei();                   <%'小計表示'%>

}

<%'
'************************************************************************
'*  JS関数名    : asChangeTaxRateCalculateKubun
'*  機能概要    : 消費税計算区分の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'*              : Rev 25.6.19  V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303）-テストリリース後対応 by 山下
'************************************************************************
%>
function asChangeTaxRateCalculateKubun() {

    var xKubun = $("input[name=lngTaxRateCalculateKubun]:checked").val();
    switch (xKubun) {
        case "<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_ALL) %>":
            //----------全て----------

            break;
        case "<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO) %>":
            //----------企業請求単位----------

            //【合計金額欄】
            ////＜企業単位⇒チェック＞
            $("#lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").prop("checked", true);
            break;

        case "<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO) %>":
            //----------店舗請求単位----------
            
            //【合計金額欄】
            ////＜店舗単位⇒チェック＞
            $("#lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").prop("checked", true);
            break;

        case "<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON) %>":
            //----------部門請求単位----------
            
            //【合計金額欄】
            ////＜部門単位⇒チェック＞
            $("#lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").prop("checked", true);
            break;
            
        case "<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO) %>":
            //----------営業所請求単位----------
            
            //【合計金額欄】
            ////＜営業所単位⇒チェック＞
            $("#lngGokeiSum_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").prop("checked", true);
            break;

        case "<% cwStr(P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO) %>":
            //----------伝票単位----------

            break;
    }
    
    <%'初期表示時、リセット時はクッキーを優先させるため、かつ他項目変更時には呼ばないため'%>
    asChangeDisable();
}



<%'
'************************************************************************
'*  JS関数名    : asChangeGokeiSum
'*  機能概要    : 合計金額欄の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>
function asChangeGokeiSum() {


    var xKaipage = $("#idGokeiSum input[name=lngGokeiSum]:checked").val();
    switch (xKaipage) {
        case "<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>":
            //----------企業単位----------
            
            //【改ページ単位】
            //＜企業単位/店舗単位⇒活性　営業所単位⇒非活性＞
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").prop("disabled", false);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").prop("disabled", false);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").prop("disabled", false);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").prop("disabled", true);
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").css("color","black");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").css("color","black");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").css("color","black");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").css("color","gray");

            //＜営業所単位⇒非活性＞（営業所がチェックされてるときは、企業にチェックする）
            var xKaipage = $("#idKaipage input[name=lngKaiPage]:checked").val();
            if (xKaipage == "<% cwStr(P_CON_PAGE_TANI_EIGYOUSYO) %>") {
                $("#lngKaiPage_<% cwStr(P_CON_PAGE_TANI_KIGYO) %>").prop("checked", true);
            }
            break;

        case "<% cwStr(P_CON_GOKEI_SUM_TENPO) %>":
            //----------店舗単位----------
            
            //【改ページ単位】
            ////＜企業単位/営業所単位⇒非活性　店舗単位⇒活性＞
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").prop("disabled", true);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").prop("disabled", false);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").prop("disabled", false);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").prop("disabled", true);
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").css("color","gray");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").css("color","black");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").css("color","black");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").css("color","gray");
            
            
            //＜企業単位⇒非活性＞（企業がチェックされてるときは、店舗にチェックする）
            var xKaipage = $("#idKaipage input[name=lngKaiPage]:checked").val();
            if (xKaipage == "<% cwStr(P_CON_PAGE_TANI_KIGYO) %>") {
                $("#lngKaiPage_<% cwStr(P_CON_PAGE_TANI_TENPO) %>").prop("checked", true);
            }
            //＜営業所単位⇒非活性＞（営業所がチェックされてるときは、店舗にチェックする）
            var xKaipage = $("#idKaipage input[name=lngKaiPage]:checked").val();
            if (xKaipage == "<% cwStr(P_CON_PAGE_TANI_EIGYOUSYO) %>") {
                $("#lngKaiPage_<% cwStr(P_CON_PAGE_TANI_TENPO) %>").prop("checked", true);
            }

            break;

        case "<% cwStr(P_CON_GOKEI_SUM_BUMON) %>":
            //----------部門単位----------
            
            //【改ページ単位】
            ////＜企業単位/店舗単位/営業所単位⇒非活性＞
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").prop("disabled", true);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").prop("disabled", true);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").prop("disabled", false);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").prop("disabled", true);
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").css("color","gray");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").css("color","gray");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").css("color","black");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").css("color","gray");
            
            //部門にチェックする
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").prop("checked", true);

            break;

        case "<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>":
            //----------営業所単位----------
            
            //【改ページ単位】
            ////＜営業所単位⇒活性＞
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").prop("disabled", false);
            ////＜企業単位/店舗単位/部門単位⇒非活性＞
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").prop("disabled", true);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").prop("disabled", true);
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").prop("disabled", true);
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_KIGYO) %>").css("color","gray");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_TENPO) %>").css("color","gray");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_BUMON) %>").css("color","gray");
            $("#lblKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").css("color","black");
            
            //営業所にチェックする
            $("#lngKaiPage_<% cwStr(P_CON_GOKEI_SUM_EIGYOUSYO) %>").prop("checked", true);

            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKaipage
'*  機能概要    : 改ページ単位の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>
function asChangeKaipage() {


    var xKaipage = $("#idKaipage input[name=lngKaiPage]:checked").val();
    switch (xKaipage) {
        case "<% cwStr(P_CON_PAGE_TANI_KIGYO) %>":
            //----------企業単位----------

            //【明細出力内容】
            //（営業所合計がチェックされてるときは、店舗合計にチェックする）
            if ($("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val() == "<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>") {
                $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").prop("checked", true);
            }
            //＜店舗/部門合計⇒活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").prop("disabled", false);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").css("color","black");
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").prop("disabled", false);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").css("color","black");
            //＜営業所合計⇒非活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").prop("disabled", true);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").css("color","gray");


            break;

        case "<% cwStr(P_CON_PAGE_TANI_TENPO) %>":
            //----------店舗単位----------

            //【明細出力内容】
            //（営業所合計がチェックされてるときは、店舗合計にチェックする）
            if ($("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val() == "<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>") {
                $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").prop("checked", true);
            }
            //＜店舗/部門合計⇒活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").prop("disabled", false);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").css("color","black");
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").prop("disabled", false);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").css("color","black");
            //＜営業所合計⇒非活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").prop("disabled", true);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").css("color","gray");

            break;

        case "<% cwStr(P_CON_PAGE_TANI_BUMON) %>":
            //----------部門単位----------
            //【合計金額欄】


            //【明細出力内容】
            //＜店舗合計⇒非活性＞（店舗/営業所合計がチェックされてるときは、部門計にチェックする）
            if ($("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val() == "<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>" || $("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val() == "<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>") {
                $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").prop("checked", true);
            }
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").prop("disabled", true);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").css("color","gray");
            //＜営業所合計⇒非活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").prop("disabled", true);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").css("color","gray");

            //＜それ以外⇒活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").prop("disabled", false);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").css("color","black");
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSUM) %>").prop("disabled", false);
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_DENPYO) %>").prop("disabled", false);

            break;

        case "<% cwStr(P_CON_PAGE_TANI_EIGYOUSYO) %>":
            //----------営業所単位----------

            //【明細出力内容】
            //（店舗/部門合計がチェックされてるときは、営業所合計にチェックする）
            if ($("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val() == "<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>" || $("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val() == "<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>") {
                $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").prop("checked", true);
            }
            //＜営業所合計⇒活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").prop("disabled", false);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>").css("color","black");
            //＜店舗/部門合計⇒非活性＞
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").prop("disabled", true);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>").css("color","gray");
            $("#lngMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").prop("disabled", true);
            $("#lblMeisaiDetail_<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>").css("color","gray");

            break;
                        
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeMeisaiDetail
'*  機能概要    : 明細出力内容の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>
function asChangeMeisaiDetail() {
    var xMeisaiDetail = $("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val();
    switch (xMeisaiDetail) {
        case "<% cwStr(P_CON_MEISAI_DETAIL_TENPOSUM) %>":
            //----------店舗合計----------
            //【小計表示】
            //＜営業所以外⇒非活性＞
            $("#blnIsTenpoShokei").prop("disabled", true);
            $("#blnIsBumonShokei").prop("disabled", true);
            $("#blnIsEigyousyoShokei").prop("disabled", false);    //＜営業所⇒活性＞
            $("#blnIsKamokuShokei").prop("disabled", true);
            $("#blnIsDenpyoShokei").prop("disabled", true);

            $("#lblIsTenpoShokei").css("color","gray");
            $("#lblIsBumonShokei").css("color","gray");
            $("#lblIsEigyousyoShokei").css("color","black");      //＜営業所⇒活性＞
            $("#lblIsKamokuShokei").css("color","gray");
            $("#lblIsDenpyoShokei").css("color","gray");
            
            break;

        case "<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>":
            //----------部門合計----------
            //【小計表示】
            $("#blnIsTenpoShokei").prop("disabled", false);       //＜店舗⇒活性＞
            $("#blnIsBumonShokei").prop("disabled", true);
            $("#blnIsEigyousyoShokei").prop("disabled", false);   //＜営業所⇒活性＞
            $("#blnIsKamokuShokei").prop("disabled", true);
            $("#blnIsDenpyoShokei").prop("disabled", true);

            $("#lblIsTenpoShokei").css("color","black");          //＜店舗⇒活性＞
            $("#lblIsBumonShokei").css("color","gray");
            $("#lblIsEigyousyoShokei").css("color","black");      //＜営業所⇒活性＞
            $("#lblIsKamokuShokei").css("color","gray");
            $("#lblIsDenpyoShokei").css("color","gray");

            break;
            
        case "<% cwStr(P_CON_MEISAI_DETAIL_EIGYOUSYOSUM) %>":
            //----------営業所合計----------
            //【小計表示】
            //＜すべて⇒非活性＞
            $("#blnIsTenpoShokei").prop("disabled", true);
            $("#blnIsBumonShokei").prop("disabled", true);
            $("#blnIsEigyousyoShokei").prop("disabled", true);
            $("#blnIsKamokuShokei").prop("disabled", true);
            $("#blnIsDenpyoShokei").prop("disabled", true);

            $("#lblIsTenpoShokei").css("color","gray");
            $("#lblIsBumonShokei").css("color","gray");
            $("#lblIsEigyousyoShokei").css("color","gray");
            $("#lblIsKamokuShokei").css("color","gray");
            $("#lblIsDenpyoShokei").css("color","gray");

            break;

        case "<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSUM) %>":
            //----------伝票合計(店舗部門順)----------
            //【小計表示】
            $("#blnIsTenpoShokei").prop("disabled", false);       //＜店舗小計⇒活性＞
            $("#blnIsBumonShokei").prop("disabled", false);       //＜部門小計⇒活性＞ 
            $("#blnIsEigyousyoShokei").prop("disabled", true);    //＜営業所  ⇒活性＞
            $("#blnIsKamokuShokei").prop("disabled", false);      //＜科目小計⇒活性＞
            $("#blnIsDenpyoShokei").prop("disabled", true);

            $("#lblIsTenpoShokei").css("color","black");          //＜店舗小計⇒活性＞
            $("#lblIsBumonShokei").css("color","black");          //＜部門小計⇒活性＞ 
            $("#lblIsEigyousyoShokei").css("color","gray");
            $("#lblIsKamokuShokei").css("color","black");         //＜科目小計⇒活性＞
            $("#lblIsDenpyoShokei").css("color","gray");

            break;

        case "<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRESUM) %>":
            //----------伝票合計(仕入先営業所順)----------
            //【小計表示】
            $("#blnIsTenpoShokei").prop("disabled", true);
            $("#blnIsBumonShokei").prop("disabled", true);
            $("#blnIsEigyousyoShokei").prop("disabled", false);   //＜営業所  ⇒活性＞
            $("#blnIsKamokuShokei").prop("disabled", true);
            $("#blnIsDenpyoShokei").prop("disabled", true);

            $("#lblIsTenpoShokei").css("color","gray");
            $("#lblIsBumonShokei").css("color","gray");
            $("#lblIsEigyousyoShokei").css("color","black");      //＜営業所  ⇒活性＞
            $("#lblIsKamokuShokei").css("color","gray");
            $("#lblIsDenpyoShokei").css("color","gray");

            break;

        case "<% cwStr(P_CON_MEISAI_DETAIL_DENPYO) %>":
            //----------伝票明細(店舗部門順)----------
            //【小計表示】
            $("#blnIsTenpoShokei").prop("disabled", false);      //＜店舗小計⇒活性＞
            $("#blnIsBumonShokei").prop("disabled", false);      //＜部門小計⇒活性＞ 
            $("#blnIsEigyousyoShokei").prop("disabled", true);
            $("#blnIsKamokuShokei").prop("disabled", false);     //＜科目小計⇒活性＞
            $("#blnIsDenpyoShokei").prop("disabled", false);     //＜伝票小計⇒活性＞

            $("#lblIsTenpoShokei").css("color","black");         //＜店舗小計⇒活性＞
            $("#lblIsBumonShokei").css("color","black");         //＜部門小計⇒活性＞ 
            $("#lblIsEigyousyoShokei").css("color","gray");
            $("#lblIsKamokuShokei").css("color","black");        //＜科目小計⇒活性＞
            $("#lblIsDenpyoShokei").css("color","black");        //＜伝票小計⇒活性＞

            break;

        case "<% cwStr(P_CON_MEISAI_DETAIL_DENPYOSHIIRE) %>":
            //----------伝票明細(仕入先営業所順)----------
            //【小計表示】
            $("#blnIsTenpoShokei").prop("disabled", true);
            $("#blnIsBumonShokei").prop("disabled", true);
            $("#blnIsEigyousyoShokei").prop("disabled", false);  //＜営業所  ⇒活性＞
            $("#blnIsKamokuShokei").prop("disabled", true);
            $("#blnIsDenpyoShokei").prop("disabled", false);     //＜伝票小計⇒活性＞

            $("#lblIsTenpoShokei").css("color","gray");
            $("#lblIsBumonShokei").css("color","gray");
            $("#lblIsEigyousyoShokei").css("color","black");     //＜営業所  ⇒活性＞
            $("#lblIsKamokuShokei").css("color","gray");
            $("#lblIsDenpyoShokei").css("color","black");        //＜伝票小計⇒活性＞

            break;

    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShoukei
'*  機能概要    : 小計表示の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.10.31 【保守対応】店舗小計表示選択時のみ部門小計表示選択可能に対応（help-1566） by 力久
'************************************************************************
%>
function asChangeShoukei() {

    var xMeisaiDetail = $("#idMeisaiDetail input[name=lngMeisaiDetail]:checked").val(); //明細出力

    if(xMeisaiDetail != "<% cwStr(P_CON_MEISAI_DETAIL_BUMONSUM) %>"){
        var xTenpoShokei = $("#blnIsTenpoShokei:checked:enabled").val();
        if(xTenpoShokei == 1){
            $("#blnIsBumonShokei").prop("disabled",false);
            $("#lblIsBumonShokei").css("color","black");
        }else{
            $("#blnIsBumonShokei").prop("disabled",true);
            $("#lblIsBumonShokei").css("color","gray");
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.hidSelEigyoshoNm = afAjaxSearch_EscapeSJIS($("#lngEigyosho option:selected").text());

    var xArrCd;
    var xArrNm;

    //先頭企業名称を取得
    xArrCd = $("#lngKigyo").val();
    xArrNm = $("#lngKigyo option[value=" + xArrCd[0] + "]").text();
    xDataMap.hidSelKigyoNm = afAjaxSearch_EscapeSJIS(xArrNm);

    //先頭店舗名称を取得
    xArrCd = $("#lngTenpo").val();
    xArrNm = $("#lngTenpo option[value=" + xArrCd[0] + "]").text();
    xDataMap.hidSelTenpoNm = afAjaxSearch_EscapeSJIS(xArrNm);

    //検索画面の選択値をHiddenにセット（選択データ出力ボタン押下時に使用）
    $("#hidSelTiashoDateMethod").val(xDataMap["lngTaishoDateMethod"]);
    $("#hidSelDateFrom").val(xDataMap["dateDateFrom"]);
    $("#hidSelDateTo").val(xDataMap["dateDateTo"]);
    $("#hidSelGetsudoDate").val(xDataMap["dateDetsudoDate_Y"] + "/" + xDataMap["dateDetsudoDate_M"]);
    $("#hidSelKaikakezumi").val(xDataMap["blnIsKaikakezumi"]);
    $("#hidSelEigyoshoCd").val(xDataMap["lngEigyosho"]);
    $("#hidSelEigyoshoNm").val($("#lngEigyosho option:selected").text());
    $("#hidSelKigyoCd").val(xDataMap["lngKigyo"]);
    $("#hidSelTenpoCd").val(xDataMap["lngTenpo"]);

    $("#hidSelKaiPage").val(xDataMap["lngKaiPage"]);
    $("#hidSelGokeiSum").val(xDataMap["lngGokeiSum"]);
    $("#hidSelMeisaiDetail").val(xDataMap["lngMeisaiDetail"]);
    $("#hidSelKingakuDisp").val(xDataMap["lngKingakuDisp"]);
    $("#hidSelTaxRateCalculateKubun").val(xDataMap["lngTaxRateCalculateKubun"]);

    if($("#blnIsTenpoShokei").prop('disabled')) {
        $("#hidSelTenpoShokei").val(0);
    }else{
        $("#hidSelTenpoShokei").val(xDataMap["blnIsTenpoShokei"]);
    }

    if($("#blnIsBumonShokei").prop('disabled')) {
        $("#hidSelBumonShokei").val(0);
    }else{
        $("#hidSelBumonShokei").val(xDataMap["blnIsBumonShokei"]);
    }
    
    if($("#blnIsEigyousyoShokei").prop('disabled')) {
        $("#hidSelEigyousyoShokei").val(0);
    }else{
        $("#hidSelEigyousyoShokei").val(xDataMap["blnIsEigyousyoShokei"]);
    }

    <%If aplngMenuPhase = P_CON_MENU_URIKAKE Then%>
        $("#hidSelKamokuShokei").val(0);
    <%Else%>
        if($("#blnIsKamokuShokei").prop('disabled')) {
            $("#hidSelKamokuShokei").val(0);
        }else{
            $("#hidSelKamokuShokei").val(xDataMap["blnIsKamokuShokei"]);
        }
    <%End If%>

    if($("#blnIsDenpyoShokei").prop('disabled')) {
        $("#hidSelDenpyoShokei").val(0);
    }else{
        $("#hidSelDenpyoShokei").val(xDataMap["blnIsDenpyoShokei"]);
    }
    xDataMap.isChoai = isChoai;


    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tur050/kensakuLoad_meisai.asp"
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
        apMeisaiParameter.addFormDefById("hidDataCount_On");
        apMeisaiParameter.addFormDefById("hidMenuPhase");

        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
            apMeisaiParameter.addFormDefById("lngKigyoCd_" + xIdx);
            apMeisaiParameter.addFormDefById("blnOutputFlg_" + xIdx);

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
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {

    //①表示しているページで「出力：ON」のデータが1件以上あるかチェック
    var xlngRecordCnt = $("#lngRecordCnt").val();
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        if($("#blnOutputFlg_" + xIdx).prop('checked')) {
            return true;
        }
    }

    //②表示しているページ以外で「出力：ON」のデータが1件以上あるかチェック
    if ($("#hidDataCount_On").val() == 0) {
        alert("出力を一つ以上選択してください");
        return false;
    }


    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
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
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap.isChoai = isChoai;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tur050/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asInsertPdfData
'*  機能概要    : 選択データ出力処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
%>
function asInsertPdfData() {
    <%' 明細Div・コマンドボタンを非表示 '%>

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();

    xDataMap.hidSelTiashoDateMethod = $("#hidSelTiashoDateMethod").val();
    xDataMap.hidSelGetsudoDate = $("#hidSelGetsudoDate").val();
    xDataMap.hidSelDateFrom = $("#hidSelDateFrom").val();
    xDataMap.hidSelDateTo = $("#hidSelDateTo").val();
    xDataMap.hidSelKaikakezumi = $("#hidSelKaikakezumi").val();

    xDataMap.hidSelEigyoshoCd = $("#hidSelEigyoshoCd").val();
    xDataMap.hidSelEigyoshoNm = afAjaxSearch_EscapeSJIS($("#hidSelEigyoshoNm").val());
    xDataMap.hidSelKigyoCd = $("#hidSelKigyoCd").val();
    xDataMap.hidSelTenpoCd = $("#hidSelTenpoCd").val();
    xDataMap.hidSelKaiPage = $("#hidSelKaiPage").val();
    xDataMap.hidSelGokeiSum = $("#hidSelGokeiSum").val();
    xDataMap.hidSelMeisaiDetail = $("#hidSelMeisaiDetail").val();
    xDataMap.hidSelKingakuDisp = $("#hidSelKingakuDisp").val();
    xDataMap.hidSelTaxRateCalculateKubun = $("#hidSelTaxRateCalculateKubun").val();
    xDataMap.hidSelTenpoShokei = $("#hidSelTenpoShokei").val();
    xDataMap.hidSelBumonShokei = $("#hidSelBumonShokei").val();
    xDataMap.hidSelEigyousyoShokei = $("#hidSelEigyousyoShokei").val();
    xDataMap.hidSelKamokuShokei = $("#hidSelKamokuShokei").val();
    xDataMap.hidSelDenpyoShokei = $("#hidSelDenpyoShokei").val();
    xDataMap.hidKingakuDispFlg = $("#hidKingakuDispFlg").val();
    xDataMap.isChoai = isChoai;

    xDataMap.hidFormatPage = csLoadCookie("hidPage", "<% cwStr(P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM) %>");
    xDataMap.hidFormatDate = csLoadCookie("hidDate", "<% cwStr(P_CON_FORMAT_DATE_NENGAPPI) %>");
    xDataMap.hidFormatTime = csLoadCookie("hidTime", "<% cwStr(P_CON_FORMAT_TIME_HH24MM) %>");

    asDebugShowMap(xDataMap, "asInsertPdfData");

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asInsertPdfData"
        ,url        : "../tur050/kensakuAjax_create_output_data.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 出力履歴画面表示 '%>
                    asOpenLayerPreviewHistory(json.strShoriId);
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
'*  JS関数名    : asOpenPopupKaikakejimeLayer
'*  機能概要    : 買掛締状況一覧レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
%>
var apResultKaikakejimeLayer;
function asOpenPopupKaikakejimeLayer() {
    <%' ajaxWait画像を表示 '%>
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.isChoai = isChoai;
    asDebugShowMap(xDataMap, "asOpenPopupKaikakejimeLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMain_Kaikakejime").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Kaikakejime"
        ,name       : "asOpenPopupKaikakejimeLayer"
        ,url        : "../tur050/kensakuAjax_KaikakejimeLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%'レイヤ表示後一番左にスクロール '%>
            asShowLayer("divKaikakejimeLayer");
            $(window).scrollLeft(0);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asAdjustMenuMeisaiLayout();
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            asShowLayer("divKaikakejimeLayer");
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupSetteiLayer(vIdx)
'*  機能概要    : 金額計算設定内容レイヤ表示(ajax)
'*  引数        : vIdx:行番号
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
%>
var apResultSetteiLayer;
function asOpenPopupSetteiLayer(vIdx) {
    <%' ajaxWait画像を表示 '%>

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName          : $("#strLogName").val()
        ,lngKigyoCd         : $("#lngKigyoCd_" + vIdx).val() 
        ,strKigyoNm         : afAjaxSearch_EscapeSJIS($("#lngKigyoNm_" + vIdx).val())
        ,lngMenuPhase       : $("#hidMenuPhase").val() 
        ,isChoai            : isChoai
    };
    if (isChoai) {
        xDataMap["lngShiiresakiCd"] = $("#lngJuchuShiiresakiCd_" + vIdx).val();
    }
    
    asDebugShowMap(xDataMap, "asOpenPopupSetteiLayer")

    <%' レイヤ明細Divをクリア '%>
    $("#divMain_Settei").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Settei"
        ,name       : "asOpenPopupSetteiLayer"
        ,url        : "../tur050/kensakuAjax_SetteiLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%'レイヤ表示後一番左にスクロール '%>
            asShowLayer("divSetteiLayer");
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
            asShowLayer("divSetteiLayer");
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asOpenLayerPreviewHistory
'*  機能概要    : 出力履歴レイヤー表示
'*  引数        : vReloadJudgeShoriId : 履歴レイヤーリロードの判断になる処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
%>
function asOpenLayerPreviewHistory(vReloadJudgeShoriId) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.strShoriId = vReloadJudgeShoriId
    xDataMap.isChoai = isChoai;
    asDebugShowMap(xDataMap, "asOpenLayerPreviewHistory")
    <%' 明細Divをクリア '%>
    $("#divMain_PreviewHistrory").html("");
    $("#spanMessage_PreviewHistrory").html("");
    
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_PreviewHistrory"
        ,name       : "asOpenLayerPreviewHistory"
        ,url        : "../tur050/kensakuAjax_historyLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOpenLayerPreviewHistory_success
        ,error      : asOpenLayerPreviewHistory_error
        ,complete   : asOpenLayerPreviewHistory_complete
    });
}
function asOpenLayerPreviewHistory_success(responseText, textStatus, jqXHR) {
    <%'明細Div・コマンドボタンを表示 '%>
    $("#divMain_PreviewHistrory").show();
    asShowLayer("divPreviewHistoryLayer");

    switch ($("#hidMeisaiSearchResult_history").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%' リロード対象の処理IDが設定されていれば、5秒後にリロード '%>
            if( $("#hidPreviewHistoryLayer_ReloadShoriId").val() != "0" ){
                setTimeout(function(){
                    if ($("#divPreviewHistoryLayer").css("display") == "block") {
                        asOpenLayerPreviewHistory($("#hidPreviewHistoryLayer_ReloadShoriId").val());
                    }
                }, 5000);
            }
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            break;
        default:
            <%' エラー '%>
            break;
    }
}
function asOpenLayerPreviewHistory_error(responseText, textStatus, jqXHR) {

    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOpenLayerPreviewHistory_complete(responseText, textStatus, jqXHR) {

    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : vShoriId : 出力対象の処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.6.9 新規作成 by 藤本
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
%>
function asPreview(vShoriId) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.strShoriId = vShoriId
    xDataMap.isChoai = isChoai;
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asPreview"
        ,url        : "../tur050/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tur050/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                    xUrl = xUrl + "&hidMenuPhase=" + json.strMenuPhase;
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_PreviewHistory(json.strResultMessage);
                    break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_PreviewHistory("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

/*
'************************************************************************
'*  JS関数名    : asShowMessage_PreviewHistory
'*  機能概要    : 指定メッセージを表示する(履歴レイヤー)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.6.9 新規作成 by 藤本
'************************************************************************
*/
function asShowMessage_PreviewHistory(vMessage) {
    $("#spanMessage_PreviewHistrory").html(vMessage);
    $("#idMessageBlock_PreviewHistrory").show();
    afAjaxWaitHide();
}

<%
'******
'*----- 新規登録レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Kaikakejime
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
function asShowMessage_Kaikakejime(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asClickAllSelectButton
'*  機能概要    : 全選択ボタン押下時
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'************************************************************************
%>
function asClickAllSelectButton() {
    <%'編集フラグ'%>
    apblnModified = true;
    $('#divResult_MeisaiSearch input:not(:disabled).blnOutputFlg').prop('checked', true);
}
// -->
</script>
<%
End Sub
%>
