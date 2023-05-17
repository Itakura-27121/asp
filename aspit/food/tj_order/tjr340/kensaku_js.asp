<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If apblnIsShiire Then
        '営業所セレクトを使用
        Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", agblnDebugMode)
        Call csIncludeEigyoshoSearchHeader_Shiiresaki(True, agblnDebugMode)
        '企業セレクトを使用
        Call asIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", agblnDebugMode)
        Call asIncludeKigyoSearchHeader_Shiiresaki(True, agblnDebugMode)
        Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Shiiresaki(True, agblnDebugMode)
    Else
        '仕入先セレクト・検索レイヤを使用
        Call csIncludeShiiresakiSelectHeader_Param("lngShiiresaki", agblnDebugMode)
        Call csIncludeShiiresakiSelectHeader_Param("arrMultiShiiresaki", agblnDebugMode)
        Call csIncludeShiiresakiSearchHeader_Param(True, agblnDebugMode)
        If Not(apblnIsTenpo) Then
            '店舗セレクト・検索レイヤを使用
            Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
            Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
        End If
    End If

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
var apShiireDayDateFrom;
var apShiireDayDateTo;
var apNouhinDayDateFrom;
var apNouhinDayDateTo;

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
    apShiireDayDateFrom = cfCreateDateObj("dateShiireDayDateFrom", "仕入日(From)");
    apShiireDayDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apShiireDayDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apShiireDayDateTo = cfCreateDateObj("dateShiireDayDateTo", "仕入日(To)");
    apShiireDayDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apShiireDayDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
    apNouhinDayDateFrom = cfCreateDateObj("dateNouhinDayDateFrom", "納品日(From)");
    apNouhinDayDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apNouhinDayDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apNouhinDayDateTo = cfCreateDateObj("dateNouhinDayDateTo", "納品日(To)");
    apNouhinDayDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apNouhinDayDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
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
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgShiireDayDateFrom_Calender":  <%' 『仕入日(From)』（カレンダー） '%>
            apShiireDayDateFrom.showCalendar();
            break;
        case "imgShiireDayDateTo_Calender":    <%' 『仕入日(To)』（カレンダー） '%>
            apShiireDayDateTo.showCalendar();
            break;
        case "imgNouhinDayDateFrom_Calender":  <%' 『納品日(From)』（カレンダー） '%>
            apNouhinDayDateFrom.showCalendar();
            break;
        case "imgNouhinDayDateTo_Calender":    <%' 『納品日(To)』（カレンダー） '%>
            apNouhinDayDateTo.showCalendar();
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
    $(document).on("click", "#idHachuNouhinNoShiteiMethod input[name=lngHachuNouhinNoShiteiMethod]", asChangeHachuNouhinNoShiteiMethod);
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateShiireDayDateFrom_Y, #dateShiireDayDateFrom_M, #dateShiireDayDateFrom_D", apShiireDayDateFrom.setWeekName);
    $(document).on("change", "#dateShiireDayDateTo_Y, #dateShiireDayDateTo_M, #dateShiireDayDateTo_D", apShiireDayDateTo.setWeekName);
    $(document).on("change", "#dateNouhinDayDateFrom_Y, #dateNouhinDayDateFrom_M, #dateNouhinDayDateFrom_D", apNouhinDayDateFrom.setWeekName);
    $(document).on("change", "#dateNouhinDayDateTo_Y, #dateNouhinDayDateTo_M, #dateNouhinDayDateTo_D", apNouhinDayDateTo.setWeekName);
    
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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
    asChangeHachuNouhinNoShiteiMethod();
    apShiireDayDateFrom.setWeekName();
    apShiireDayDateTo.setWeekName();
    apNouhinDayDateFrom.setWeekName();
    apNouhinDayDateTo.setWeekName();
    asChangeShiireDayShitei();
    asChangeNouhinDayShitei();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        <% If apblnIsShiire Then%>
            $("img[name=imgCmdHakkou]").show();
        <% Else%>
            $("img[name=imgCmdPreview]").hide();
        <% End If%>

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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
function afValidateInput(){
    var $xObj;
    var xPreVal
    
    <%'仕入日付, 納品日：日付妥当性チェック・大小比較チェック '%>
    <% If apblnIsShiire Then%>
        var xShitei = $("#idNouhinDayShitei input[name=lngNouhinDayShitei]:checked").val();
        var $xFromY = $("#dateNouhinDayDateFrom_Y");
        var $xFromM = $("#dateNouhinDayDateFrom_M");
        var $xFromD = $("#dateNouhinDayDateFrom_D");
        var $xToY = $("#dateNouhinDayDateTo_Y");
        var $xToM = $("#dateNouhinDayDateTo_M");
        var $xToD = $("#dateNouhinDayDateTo_D");
    <% Else %>
        var xShitei = $("#idShiireDayShitei input[name=lngShiireDayShitei]:checked").val();
        var $xFromY = $("#dateShiireDayDateFrom_Y");
        var $xFromM = $("#dateShiireDayDateFrom_M");
        var $xFromD = $("#dateShiireDayDateFrom_D");
        var $xToY = $("#dateShiireDayDateTo_Y");
        var $xToM = $("#dateShiireDayDateTo_M");
        var $xToD = $("#dateShiireDayDateTo_D");
    <% End If %>
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    if (xShitei == <% CwStr(P_CON_DATE_SHITEI_MULTIPLE) %>){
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

    <%'数量:数値チェック(12,0) '%>
    var xHacchuNouhinNoShitei = $("#idHachuNouhinNoShiteiMethod input[name=lngHachuNouhinNoShiteiMethod]:checked").val();
    if (xHacchuNouhinNoShitei == <% CwStr(G_CON_SHITEI_METHOD_VALUE) %>){
        $xObj = $("#strHachuNouhinNoFrom");
        xPreVal = $xObj.val();
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 12, 0)) {
            return false;
        }else{
            $xObj.val(xPreVal);
        }
    }else{
        $xObj = $("#strHachuNouhinNo");
        $xObj2 = $("#strHachuNouhinNoTemp");
        xPreVal = $xObj.val();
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
                if (!cfValidateIsCode_jQueryObj($xObj2, 0)) {
                    $xObj.focus();
                    return false;
                }
                
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 12)) {
                    $xObj.focus();
                    return false;
                }
            } else {
                xArray.splice(xIdx, 1);
            }
        }
        $xObj.val(xPreVal);
    }

    $xObj = $("#strBikouFrom");
    xPreVal = $xObj.val();
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 12, 0)) {
        return false;
    }else{
        $xObj.val(xPreVal);
    }

    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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
'*  JS関数名    : asChangeHachuNouhinNoShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
function asChangeHachuNouhinNoShiteiMethod() {
    var xHachuNouhinNoShiteiMethod = $("#idHachuNouhinNoShiteiMethod input[name=lngHachuNouhinNoShiteiMethod]:checked").val();
    switch (xHachuNouhinNoShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定
        $("#strHachuNouhinNoFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strHachuNouhinNoTo").prop("disabled", true).addClass("txtDisabled");
        $("#strHachuNouhinNo").prop("disabled", true).addClass("txtDisabled");
        $("#idHachuNouhinNoTextArea").hide();
        $("#idHachuNouhinNoText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strHachuNouhinNoFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strHachuNouhinNoTo").prop("disabled", true).addClass("txtDisabled");
        $("#strHachuNouhinNo").prop("disabled", false).removeClass("txtDisabled");
        $("#idHachuNouhinNoText").hide();
        $("#idHachuNouhinNoTextArea").show();
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShiireDayShitei
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asChangeShiireDayShitei() {
    var xShiireDayShitei = $("#idShiireDayShitei input[name=lngShiireDayShitei]:checked").val();
    switch (xShiireDayShitei) {
        case "<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>":
            //指定なし
            $("#dateShiireDayDateTo_Y").prop("disabled", true).addClass("txtDisabled");
            $("#dateShiireDayDateTo_M").prop("disabled", true).addClass("txtDisabled");
            $("#dateShiireDayDateTo_D").prop("disabled", true).addClass("txtDisabled");
            $("#imgShiireDayDateTo_Calender").prop("disabled", true).removeClass("img_button point");
            $("#imgShiireDayDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER_DIS%>");
            break;
        case "<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>":
            //範囲指定
            $("#dateShiireDayDateTo_Y").prop("disabled", false).removeClass("txtDisabled");
            $("#dateShiireDayDateTo_M").prop("disabled", false).removeClass("txtDisabled");
            $("#dateShiireDayDateTo_D").prop("disabled", false).removeClass("txtDisabled");
            $("#imgShiireDayDateTo_Calender").prop("disabled", false).addClass("img_button point");
            $("#imgShiireDayDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER%>");
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeNouhinDayShitei
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asChangeNouhinDayShitei() {
    var xNouhinDayShitei = $("#idNouhinDayShitei input[name=lngNouhinDayShitei]:checked").val();
    switch (xNouhinDayShitei) {
        case "<% cwStr(P_CON_DATE_SHITEI_SINGLE) %>":
            //指定なし
            $("#dateNouhinDayDateTo_Y").prop("disabled", true).addClass("txtDisabled");
            $("#dateNouhinDayDateTo_M").prop("disabled", true).addClass("txtDisabled");
            $("#dateNouhinDayDateTo_D").prop("disabled", true).addClass("txtDisabled");
            $("#imgNouhinDayDateTo_Calender").prop("disabled", true).removeClass("img_button point");
            $("#imgNouhinDayDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER_DIS%>");
            break;
        case "<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>":
            //範囲指定
            $("#dateNouhinDayDateTo_Y").prop("disabled", false).removeClass("txtDisabled");
            $("#dateNouhinDayDateTo_M").prop("disabled", false).removeClass("txtDisabled");
            $("#dateNouhinDayDateTo_D").prop("disabled", false).removeClass("txtDisabled");
            $("#imgNouhinDayDateTo_Calender").prop("disabled", false).addClass("img_button point");
            $("#imgNouhinDayDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER%>");
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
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
        ,url        : "../tjr340/kensakuLoad_meisai.asp"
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
        <% If Not apblnIsShiire Then%>
            $("img[name=imgCmdPreview]").show();
        <% End If%>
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
        apMeisaiParameter.addFormDefById("hidAllSelectOrCansel");
        apMeisaiParameter.addFormDefById("hidlngHikaeOutput");
        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
            apMeisaiParameter.addFormDefById("blnTargetFlg_" + xIdx);
            apMeisaiParameter.addFormDefById("hidKigyoCd_" + xIdx);
            apMeisaiParameter.addFormDefById("hidShiiresakiCd_" + xIdx);
            apMeisaiParameter.addFormDefById("hidTenpoCd_" + xIdx);
            apMeisaiParameter.addFormDefById("hidNouhinDay_" + xIdx);
            apMeisaiParameter.addFormDefById("hidHacchuNouhinNo_" + xIdx);
            apMeisaiParameter.addFormDefById("hidBikou_" + xIdx);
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
    case <% cwStr(P_CON_RESULT_MAX_RECORD_COUNT_OVER) %>:
        <%' レコード件数超過 '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_MAX_RECORD_COUNT_OVER) %>");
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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
        case "imgSelectAll_MeisaiSearch":       <%'全選択'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            $("#hidAllSelectOrCansel").val(1);
            $("#hidOutputCheckFlg").val(1);
            break;
        case "imgSelectAllCancel_MeisaiSearch":       <%'全選択解除'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            $("#hidAllSelectOrCansel").val(0);
            $("#hidOutputCheckFlg").val(0);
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
        ,url        : "../tjr340/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asPrePreview
'*  機能概要    : 出力指定のチェック状態を確認(ajax)
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
function asPrePreview(vObj) {

    if ($("#hidOutputCheckFlg").val() != 1){
        if ($("input[name=blnTargetFlg]:checked").val() != 1){
            alert('出力指定を一つ以上選択してください。');
            return false;
        }
    }
    asSelectPreview(vObj)
}
<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
function asPreview(vObj) {
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
            
    <%'入力検索条件を検証する '%>
    if (!afValidateInput()) {
        return false;
    }
    <%'クッキー値保存 '%>
    apKensakuParameter.saveCookie();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strSourceId"] = vObj.name;
    xDataMap.strPdfType = "tjr340";   <%'発注書兼納品書一覧'%>
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asPreview"
        ,url        : "../tjr340/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tjr340/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                window.open(xUrl, "", xOption)
                break;
            default:
                <%' エラー '%>
                asShowMessage(json.strResultMessage);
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
            <%' 検索条件入力部非表示化 '%>
            asToggleDivKensaku(false);
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asSelectPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
function asSelectPreview(vObj) {
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strSourceId"] = vObj.name;
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asPreview"
        ,url        : "../tjr340/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tjr340/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                    xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage(json.strResultMessage);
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
            <%' 検索条件入力部非表示化 '%>
            asToggleDivKensaku(false);
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
