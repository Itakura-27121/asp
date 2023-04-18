<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)ランクAB_No.30 by 川上
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", agblnDebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If

    '業態セレクト・検索レイヤを使用
    Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", agblnDebugMode)
    Call csIncludeGyotaiSearchHeader_Param(True, agblnDebugMode)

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
var apUpdateDateFrom;
var apUpdateDateTo;
var apRangeDateFrom;

var apWindowTAR010;
var apWindowTAR030;
var apWindowTAR160;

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
    apKensakuParameter.addCookieDef("rdoHyojijun");
    apKensakuParameter.addCookieDef("rdoHyojijouken");
    apKensakuParameter.addCookieDef("rdoShuturyokuNaiyou");
    apKensakuParameter.addCookieDef("rdoTorikeshiKoumokuHhyoji");
    apKensakuParameter.addCookieDef("rdoTaishoJouken");
    apKensakuParameter.addCookieDef("rdoJikanbetuShuturyoku");
    apKensakuParameter.addCookieDef("rdoABCbensekiShuturyoku");
    apMeisaiParameter = cfCreateParameterObj();
    apReportTAR010Parameter = cfCreateParameterObj("frmOpenTAR010");
    apReportTAR030Parameter = cfCreateParameterObj("frmOpenTAR030");
    apReportTAR160Parameter = cfCreateParameterObj("frmOpenTAR160");
    <%'DateObj取得'%>
    apUpdateDateFrom = cfCreateDateObj("dateUriagebi", "売上日");
    apUpdateDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apUpdateDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apUpdateDateTo = cfCreateDateObj("dateSeisanShiireTo", "精算仕入日(To)");
    apUpdateDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apUpdateDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("img.img_button").live("click", function(){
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
            case "imgCmdPreview":    <%'『発行』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'入力検索条件を検証する '%>
                if (!afValidateInput()) {
                    break;
                }
            
                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
            
                <%'プレビュー実行'%>
                asPreview();
                break;

            case "imgBack":    <%'『戻る』（コマンド） '%>
                if($("#hidSenniProgramID").val() == 'tsf030'){
                    frmTransitionTSF030.submit();
                }else{
                    frmTransitionTSF040.submit();
                }
                break;
            case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
                asChangeKensakuDisplay();
                break;
            case "imgSeisanShiireFrom_Calender":  <%' 『売上日』（カレンダー） '%>
                apUpdateDateFrom.showCalendar();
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
    
    <%'カレンダーの設定 '%>
    $("#dateUriagebi_Y, #dateUriagebi_M, #dateUriagebi_D").live("change", apUpdateDateFrom.setWeekName);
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#rdoHyojijun_" + csLoadCookie("rdoHyojijun", <% cwStr(aplngHyojijun) %>)).prop("checked",true);
    $("#rdoHyojijouken_" + csLoadCookie("rdoHyojijouken", <% cwStr(aplngHyojijouken) %>)).prop("checked",true);
    $("#rdoShuturyokuNaiyou_" + csLoadCookie("rdoShuturyokuNaiyou", <% cwStr(aplngShuturyoku) %>)).prop("checked",true);
    $("#rdoTorikeshiKoumokuHhyoji_" + csLoadCookie("rdoTorikeshiKoumokuHhyoji", <% cwStr(aplngTorikeshiKoumokuHhyoji) %>)).prop("checked",true);
    $("#rdoTaishoJouken_" + csLoadCookie("rdoTaishoJouken", <% cwStr(aplngTaishoujouken) %>)).prop("checked",true);
    $("#rdoJikanbetuShuturyoku_" + csLoadCookie("rdoJikanbetuShuturyoku", <% cwStr(aplngShuturyokujun) %>)).prop("checked",true);
    $("#rdoABCbensekiShuturyoku_" + csLoadCookie("rdoABCbensekiShuturyoku", <% cwStr(aplngShuturyokujun_ABC) %>)).prop("checked",true);
    
    <%'表示制御 '%>
    asChangeCodeShiteiMethod();
    apUpdateDateFrom.setWeekName();
    apUpdateDateTo.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgPdfBase]").show();
        
        <%'戻るボタンを他画面から遷移時のみ表示する'%>
        if($("#hidSenniProgramID").val() != ""){
            $("img[name=imgBack]").show();
        }else{
            $("img[name=imgBack]").hide();
        }       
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function afValidateInput(){

    <%If Not apblnIsTenpo Then %>
        <%'マルチセレクトの未選択チェック（業態・店舗）'%>
        <%If Not apblnIsSV Then %>
            $xObj = $("#idGyotaiSelector");
            if ($xObj.find(":selected").length === 0) {
                alert("業態を一つ以上選択してください。");
                csFocus($xObj);
                return false;
            }
        <%End If%>

        $xObj = $("#idTenpoSelector");
        if ($xObj.find(":selected").length === 0) {
            alert("店舗を一つ以上選択してください。");
            csFocus($xObj);
            return false;
        }
    <%End If%>

    <%'伝票番号：伝票番号チェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idDenpyoBangouShiteiMethod input[name=lngDenpyoBangou]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strDenpyoBangouFrom");
        $xObj2 = $("#strDenpyoBangouTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateIsCode_jQueryObj($xObj2)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() > $xObj2.val()) {
                    alert("伝票番号の範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        $xObj = $("#strDenpyoBangou");
        $xObj2 = $("#strDenpyoBangouTemp");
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
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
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
    <%'売上日：日付妥当性チェック・大小比較チェック '%>
        var $xFromY = $("#dateUriagebi_Y");
        var $xFromM = $("#dateUriagebi_M");
        var $xFromD = $("#dateUriagebi_D");
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
        }
        var xFrom = moment($xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val()).format("YYYY/MM/DD");
        var xNow = moment().format("YYYY/MM/DD");
        var xYesterday = moment().add("days", -1).format("YYYY/MM/DD");
        if (xNow != xFrom && xYesterday != xFrom) {
            alert("当日もしくは前日のみ指定可能です");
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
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
'*  機能概要    : 伝票番号・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asChangeCodeShiteiMethod() {
    var xCodeShiteiMethod = $("#idDenpyoBangouShiteiMethod input[name=lngDenpyoBangou]:checked").val();
    switch (xCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            //値指定
            $("#strDenpyoBangouFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strDenpyoBangouTo").prop("disabled", true).addClass("txtDisabled");
            $("#strDenpyoBangou").prop("disabled", true).addClass("txtDisabled");
            $("#idDenpyoBangouTextArea").hide();
            $("#idDenpyoBangouText").show();
            $("#imgCmdDenpyo").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            //複数指定
            $("#strDenpyoBangouFrom").prop("disabled", true).addClass("txtDisabled");
            $("#strDenpyoBangouTo").prop("disabled", true).addClass("txtDisabled");
            $("#strDenpyoBangou").prop("disabled", false).removeClass("txtDisabled");
            $("#idDenpyoBangouText").hide();
            $("#idDenpyoBangouTextArea").show();
            $("#imgCmdDenpyo").hide();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strDenpyoBangouFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strDenpyoBangouTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strDenpyoBangou").prop("disabled", true).addClass("txtDisabled");
            $("#idDenpyoBangouTextArea").hide();
            $("#idDenpyoBangouText").show();
            $("#imgCmdDenpyo").hide();
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["selTenpoName"] = afAjaxSearch_EscapeSJIS($("*[name=lngTenpo] [value= '"+ $("#lngTenpo").val() +"']").text());
    xDataMap["selShiiresakiName"] = afAjaxSearch_EscapeSJIS($("*[name=lngShiiresaki] [value= '"+ $("#lngShiiresaki").val() +"']").text());
        
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tafb60/kensakuLoad_meisai.asp"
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
        apMeisaiParameter.addFormDefById("lngRcdNumber");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("lngPageHoukou");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("strSourceId");
        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;

        asConsoleLog("明細ParameterObjの初期化完了");

        if($("#strSourceId").val() == "ReDisplayMeisaiSearch"){
            $(window).scrollTop($("#hidMeisaiScrollTop").val());
        }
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
    <%' 店舗ログオン時、ページボタンを非表示化 '%>
    if(apblnIsTenpo){$(".PageButtons").hide();}
    <%' 出力内容が「総合計」時、ページボタンを非表示化 '%>
    if($("#lngShuturyoku").val()-0 == <%cwStr(P_CON_SOU_GOUKEI)%>){$(".PageButtons").hide();}
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'名称：禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#strName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            return false;
        }
        <%'数量：数値チェック(8,0) '%>
        $xObj = $("#lngSeisanShiirebi_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return false;
        }
        <%'倍率：数値チェック(4,3) '%>
        $xObj = $("#strTenpoMei_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
            return false;
        }
        <%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
        $xObj = $("#strBumonMei_" + xIdx);
        if (!cfValidateFileName_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 100)) {
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj_Id : イベント発生元判断用ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj_Id) {
    $("#strSourceId").val(vObj_Id);
    switch (vObj_Id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            $("#lngPageHoukou").val(0);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            $("#lngPageHoukou").val(2);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            $("#lngPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#lngCurrentPage").val()-2));
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            $("#lngPageHoukou").val(1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            $("#lngPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#hidMaxPage").val()-2));
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
            $("#lngPageHoukou").val(0);
            break;
        case "ReDisplayMeisaiSearch":       <%'再表示'%>
            $("#lngPageHoukou").val(0);
            break;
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
    xDataMap["idSelect_Common_Mode"] = $("#lngFcMode").val();
    xDataMap["dateUriagebi"] = $("#dateUriagebi").val();
    xDataMap["rdoHyojijouken"] = $("#lngHyojijouken").val();
    xDataMap["rdoShuturyokuNaiyou"] = $("#lngShuturyoku").val();
    xDataMap["rdoTorikeshiKoumokuHhyoji"] = $("#lngTorikeshiKoumokuHhyoji").val();
    xDataMap["rdoTaishoJouken"] = $("#lngTaishoujouken").val();
    xDataMap["rdoJikanbetuShuturyoku"] = $("#lngShuturyokujun").val();
    xDataMap["rdoABCbensekiShuturyoku"] = $("#lngShuturyokujun_ABC").val();

    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tafb60/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}



<%'
'************************************************************************
'*  JS関数名    : asPreview_tar010
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
%>
function asPreview_tar010(vKigyoCD,vTenpoCD) {

    $("#hidLogonKigyoCD_tar010" ).val();
    $("#hidKigyoCD_tar010" ).val(vKigyoCD);
    $("#hidTenpoCD_tar010" ).val(vTenpoCD);
    $("#hidUriagebi_tar010" ).val($("#strUriagebi_kensaku").val());
    $("#hidHyojijouken_tar010" ).val($("#lngHyojijouken").val());
    $("#hidFcMode_tar010" ).val($("#lngFcMode").val());
    $("#hidWorkCreateDate_tar010" ).val($("#strWorkCreateDate").val());

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apReportTAR010Parameter.getDataMap();

    if ($("#hidUriagebi_tar010" ).val() >= $("#strReducedTaxRateStartDate" ).val()){
        xDataMap.strPdfType = "tafb60k_1";
    } else {
        xDataMap.strPdfType = "tafb60_1";
    }

    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asPreview"
        ,url        : "../tafb60/tar010/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tafb60/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                    xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                    xUrl = xUrl + "&hidTitleBrowser=売上速報（日報）";
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage(json.strResultMessage);
                    <%'一番上にスクロールさせる '%>
                    $(window).scrollTop(0);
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
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asPreview_tar030
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asPreview_tar030(vKigyoCD,vTenpoCD) {

    $("#hidLogonKigyoCD_tar030" ).val();
    $("#hidKigyoCD_tar030" ).val(vKigyoCD);
    $("#hidTenpoCD_tar030" ).val(vTenpoCD);
    $("#hidUriagebi_tar030" ).val($("#strUriagebi_kensaku").val());
    $("#hidTaishoujouken_tar030" ).val($("#lngTaishoujouken").val());
    $("#hidShuturyokujun_tar030" ).val($("#lngShuturyokujun").val());
    $("#hidFcMode_tar030" ).val($("#lngFcMode").val());
    $("#hidWorkCreateDate_tar030" ).val($("#strWorkCreateDate").val());

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apReportTAR030Parameter.getDataMap();
    xDataMap.strPdfType = "tafb60_2";

    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asPreview"
        ,url        : "../tafb60/tar030/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tafb60/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                    xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                    xUrl = xUrl + "&hidTitleBrowser=売上速報（時間別売上）";
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage(json.strResultMessage);
                    <%'一番上にスクロールさせる '%>
                    $(window).scrollTop(0);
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
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asPreview_tar160
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asPreview_tar160(vKigyoCD,vTenpoCD) {

    $("#hidLogonKigyoCD_tar160" ).val();
    $("#hidKigyoCD_tar160" ).val(vKigyoCD);
    $("#hidTenpoCD_tar160" ).val(vTenpoCD);
    $("#hidUriagebi_tar160" ).val($("#strUriagebi_kensaku").val());
    $("#hidShuturyokujun_tar160" ).val($("#lngShuturyokujun_ABC").val());
    $("#hidFcMode_tar160" ).val($("#lngFcMode").val());
    $("#hidWorkCreateDate_tar160" ).val($("#strWorkCreateDate").val());

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apReportTAR160Parameter.getDataMap();
    xDataMap.strPdfType = "tafb60_3";

    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asPreview"
        ,url        : "../tafb60/tar160/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tafb60/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                    xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                    xUrl = xUrl + "&hidTitleBrowser=売上速報（ABC分析）";
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage(json.strResultMessage);
                    <%'一番上にスクロールさせる '%>
                    $(window).scrollTop(0);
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
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : vFlg 0:検索実行 1:伝票表示
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function asCheckInput(vFlg){

        <%' 必須チェック(伝票表示の場合のみ) '%>
        if (vFlg == 1){
            if ($("#strDenpyoBangouFrom").val() == ""){
                alert("伝票番号を入力してください。");
                $("#strDenpyoBangouFrom").focus();
                return false;
            }
            <%' 全角文字から半角文字へ変換 '%>
            cfConvertToHankaku_ById("strDenpyoBangouFrom");

            <%' 数値チェック '%>
            if (cfValidateIsCode_ById("strDenpyoBangouFrom", 1)==false){return false;}
        }
}

<%
'************************************************************************
'*	Javascript関数名: asOpenUriageNippou
'*	機能概要		: 『画面ボタン』押下
'*	引数			: 
'*	備考			:
'*  更新履歴        : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asOpenUriageNippou(vKigyoCD,vTenpoCD) {

    $("#hidLogonKigyoCD_tar010" ).val();
    $("#hidKigyoCD_tar010" ).val(vKigyoCD);
    $("#hidTenpoCD_tar010" ).val(vTenpoCD);
    $("#hidUriagebi_tar010" ).val($("#strUriagebi_kensaku").val());
    $("#hidHyojijouken_tar010" ).val($("#lngHyojijouken").val());
    $("#hidFcMode_tar010" ).val($("#lngFcMode").val());
    $("#hidWorkCreateDate_tar010" ).val($("#strWorkCreateDate").val());

    if (apWindowTAR010 != null && !apWindowTAR010.closed) {
        apWindowTAR010.close();
    }
    apWindowTAR010
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTAR010"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTAR010.hidStartMode.value = 2;
    frmOpenTAR010.submit();
}

<%
'************************************************************************
'*	Javascript関数名: asOpenJikanbetuUriage
'*	機能概要		: 『画面ボタン』押下
'*	引数			: 
'*	備考			:
'*  更新履歴        : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asOpenJikanbetuUriage(vKigyoCD,vTenpoCD) {
    
    $("#hidLogonKigyoCD_tar030" ).val();
    $("#hidKigyoCD_tar030" ).val(vKigyoCD);
    $("#hidTenpoCD_tar030" ).val(vTenpoCD);
    $("#hidUriagebi_tar030" ).val($("#strUriagebi_kensaku").val());
    $("#hidTaishoujouken_tar030" ).val($("#lngTaishoujouken").val());
    $("#hidShuturyokujun_tar030" ).val($("#lngShuturyokujun").val());
    $("#hidFcMode_tar030" ).val($("#lngFcMode").val());
    $("#hidWorkCreateDate_tar030" ).val($("#strWorkCreateDate").val());

    if (apWindowTAR030 != null && !apWindowTAR030.closed) {
        apWindowTAR030.close();
    }
    apWindowTAR030
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTAR030"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTAR030.hidStartMode.value = 2;
    frmOpenTAR030.submit();
}

<%
'************************************************************************
'*	Javascript関数名: asOpenABCbunseki
'*	機能概要		: 『画面ボタン』押下
'*	引数			: 
'*	備考			:
'*  更新履歴        : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asOpenABCbunseki(vKigyoCD,vTenpoCD) {

    $("#hidLogonKigyoCD_tar160" ).val();
    $("#hidKigyoCD_tar160" ).val(vKigyoCD);
    $("#hidTenpoCD_tar160" ).val(vTenpoCD);
    $("#hidUriagebi_tar160" ).val($("#strUriagebi_kensaku").val());
    $("#hidShuturyokujun_tar160" ).val($("#lngShuturyokujun_ABC").val());
    $("#hidFcMode_tar160" ).val($("#lngFcMode").val());
    $("#hidWorkCreateDate_tar160" ).val($("#strWorkCreateDate").val());

    if (apWindowTAR160 != null && !apWindowTAR160.closed) {
        apWindowTAR160.close();
    }
    apWindowTAR160
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTAR160"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes,width=1150");
    frmOpenTAR160.hidStartMode.value = 2;
    frmOpenTAR160.submit();
}

<%
'************************************************************************
'*	Javascript関数名: asExecuteTAPA9S
'*	機能概要		: 『取込ボタン』押下
'*	引数			: 
'*	備考			: 取込処理EXEを実行
'*  更新履歴        : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
function asExecuteTAPA9S(vKigyoCD,vTenpoCD,vExeKickFlg) {    
    $(".torikomi_button").hide();
    $("#torikomi_date_"+vKigyoCD+"_"+vTenpoCD).hide();    
    <%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngKigyo"] = vKigyoCD;
    xDataMap["intTenpo"] = vTenpoCD;
    xDataMap["intExeKickFlg"] = vExeKickFlg;
    xDataMap["lngShuturyoku"] = $("#lngShuturyoku").val();
    xDataMap["dateUriagebi"] = $("#dateUriagebi").val();
    xDataMap["lngHyojijouken"] = $("#lngHyojijouken").val();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asExecuteTAPA9S");
    
    <%' 明細Divをクリア '%>
    $("#divTorikomi").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divTorikomi"
        ,name       : "asExecuteTAPA9S"
        ,url        : "../tafb60/kensakuAjax_torikomi.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asExecuteTAPA9S_success
        ,error      : asExecuteTAPA9S_error
        ,complete   : asExecuteTAPA9S_complete
    });
}
function asExecuteTAPA9S_success(responseText, textStatus, jqXHR) {  
    if($("#hidExecuteTorikomi_ReloadStatus").val()-0 == <% cwStr(P_CON_STATUS_SHORITYUU) %>){
        $("#status_message_"+$("#hidExecuteTorikomi_ReloadRowNumber").val()).text('処理中');
        <%' 処理未完了のため、3秒後にリロード '%>
        setTimeout(function(){asExecuteTAPA9S($("#hidExecuteTorikomi_ReloadKigyoCD").val(),$("#hidExecuteTorikomi_ReloadTenpoCD").val(),<% cwStr(P_CON_EXE_NO_KICK) %>)}, <% cwStr(P_CON_RELOAD_TIME) %>)
    }else if($("#hidExecuteTorikomi_Status").val()-0 == <% cwStr(P_CON_STATUS_ERROR) %>){        
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        <%'一番上にスクロールさせる '%>
        $(window).scrollTop(0);
        $(".torikomi_button").show();
        $(".torikomi_date").show();     
    }else{
        $("#hidMeisaiScrollTop").val($(window).scrollTop());
        asReDisplay_MeisaiSearch("ReDisplayMeisaiSearch");
    }
}
function asExecuteTAPA9S_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asExecuteTAPA9S_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
