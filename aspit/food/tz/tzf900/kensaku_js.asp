<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
<%'ParameterObj'%>
var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;
<%'DateObj'%>
var apKetugouDate;
var apTestDate;
var apDemoDate;
var apHonbanDate
<%'タイマー'%>
var apResizeTimer;
<%'編集フラグ'%>
var apblnModified;
<%'その他画面固有'%>
var apXxxxxxxxxxx;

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
    apKensakuParameter     = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter      = cfCreateParameterObj("frmMeisai");
    apRegistParameter      = cfCreateParameterObj("frmRegist");
    apResetRegistParameter = cfCreateParameterObj("frmInsert");
    apObjMeisaiParameter   = cfCreateParameterObj("frmAnkenObj");

    <%'DateObj取得'%>
    apKetugouDate = cfCreateDateObj("Ketugou", "結合リリース日");
    apKetugouDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apKetugouDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apTestDate    = cfCreateDateObj("Test", "テストリリース日");
    apTestDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apTestDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apDemoDate    = cfCreateDateObj("Demo", "デモリリース日");
    apDemoDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apDemoDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apHonbanDate  = cfCreateDateObj("Honban", "本番リリース日");
    apHonbanDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apHonbanDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";       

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
                if (apblnModified) {
                    if (!confirm(MSG_COMF010)) {
                        break;
                    }
                }
                apblnModified = false;
            
                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
            
                <%'検索実行 '%>
                asMeisaiSearch();
                break;
            case "imgCmdInsert":    <%'『新規登録』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);

                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
            
                <%'レイヤ表示 '%>
                asOpenPopupInsertLayer(<% cwStr(P_CON_SHORI_MODE_INSERT) %>);
                break;

            case"imgRedisplay":    <%' 『最終案件No再表示ボタン』（ボタン） '%>
                <%'入力値を検証する '%>
                if (!afValidateInput_RegistLayer("<% cwStr(P_CON_REGIST_MODE_RESETINSERT) %>")) {
                    break;
                }
                <%'レイヤ表示 '%>
                asOpenPopup_ResetInsertLayer();
                break;

            case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
                asChangeKensakuDisplay();
                break;

            case "imgReset":    <%' 『入力リセット』（ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    asInitialize(true);
                }
                break;

            case "imgInsert_Layer":    <%'『登録』（管理案件情報レイヤ・ボタン） '%>
                <%'入力値を検証する '%>
                if (!afValidateInput_RegistLayer("<% cwStr(P_CON_SHORI_MODE_INSERT) %>")) {
                    break;
                }
                if (!confirm(MSG_COMF003)) {
                    break;
                }
            
                <%'登録実行 '%>
                asInsert_InsertLayer();
                break;

            case "imgUpdate_Layer":        <%'『更新』（管理案件情報レイヤ・ボタン） '%>
                <%'入力値を検証する '%>
                if (!afValidateInput_RegistLayer("<% cwStr(P_CON_SHORI_MODE_UPDATE) %>")) {
                    break;
                }
                if (!confirm(MSG_COMF003)) {
                    break;
                }
        
                <%'更新実行 '%>
                asUpdate_UpdataLayer();
                break;

            case "imgDelete_Layer":        <%'『削除』（管理案件情報レイヤ・ボタン） '%>

                if (!confirm(MSG_COMF004)) {
                    break;
                }
        
                <%'削除実行 '%>
                asDelete_DelateLayer();
                break;

            case "imgReset_Insert": <%' 『入力リセット』（案件管理情報レイヤ・ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    //新規登録か更新の分岐をする
                    if ($("#hidlngShoriModeFlg").val()-0 == <% cwStr(P_CON_SHORI_MODE_INSERT) %>){
                        asInitialize_Insert(true);
                    }else{
                        asInitialize_Updata(true)
                    }
                }
                break;

            case "imgUpdate_ObjLayer": <%'『更新』（案件管理オブジェクトレイヤ・ボタン） '%>
                if (!afValidateInput_AnkenKanriObj()){
                    break;
                }
                if (!confirm(MSG_COMF003)) {
                    break;
                }
                asUpdateAnkenObjRecord();
                break;

            case "img_KetugouCalender":   <%' 『結合リリース日』（管理案件情報レイヤ・カレンダー） '%>
                asShowCalender_Layer(apKetugouDate);
                break;

            case "img_TestCalender":      <%' 『テストリリース日』（管理案件情報レイヤ・カレンダー） '%>
                asShowCalender_Layer(apTestDate);
                break;

            case "img_DemoCalender":      <%' 『デモリリース日』（管理案件情報レイヤ・カレンダー） '%>
                asShowCalender_Layer(apDemoDate);
                break;

            case "img_HonbanCalender":    <%' 『本番リリース日』（管理案件情報レイヤ・カレンダー） '%>
                asShowCalender_Layer(apHonbanDate);
                break;

        }

        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);       
    });
          
    <%
    '---------------------------------------------------'
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>
    <%'コード・指定方法 '%>
    $(document).on("click", "#idAnkenKanriCodeMethod input[name=lngAnkenKanriCodeMethod]", asChangeAnkenKanriCodeMethod);
    $(document).on("change", "#Ketugou_Y, #Ketugou_M, #Ketugou_D", apKetugouDate.setWeekName);    <%'表示初期化処理 '%>
    $(document).on("change", "#Test_Y, #Test_M, #Test_D", apTestDate.setWeekName);
    $(document).on("change", "#Demo_Y, #Demo_M, #Demo_D", apDemoDate.setWeekName);
    $(document).on("change", "#Honban_Y, #Honban_M, #Honban_D", apHonbanDate.setWeekName);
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
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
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
    asChangeAnkenKanriCodeMethod();
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asShowCalender_Layer
'*  機能概要    : カレンダー表示
'*  引数        : vDateData : 日付データ
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asShowCalender_Layer(vDateData) {
    vDateData.top = (document.documentElement.scrollTop || document.body.scrollTop) + 30;
    vDateData.showCalendar();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function afValidateInput(){
    
    <%'案件No：コードチェック・半角文字数チェック(2/3)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var $xObjfrom;
    var $xObj3;
    var $xObj4;
    var $xObjto;
    var xMethod = $("#idAnkenKanriCodeMethod input[name=lngAnkenKanriCodeMethod]:checked").val();
    switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
            $xObj = $("#strAnkenNum_NenFrom");
            $xObj2 = $("#strAnkenNum_BangoFrom");
            $xObj3 = $("#strAnkenNum_NenTo");
            $xObj4 = $("#strAnkenNum_BangoTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsCode_jQueryObj($xObj)) {
                return false;
            }

            if ($xObj.val() == "" && $xObj2.val() != "") {
                alert("年が入力されていません");
                csFocus($xObj);
                return false;
            }

            if (!cfValidateHankakuLength_jQueryObj($xObj, 5)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>") {
                cfValidateSQL_jQueryObj($xObj3);
                if (!cfValidateIsCode_jQueryObj($xObj3)) {
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj3, 5)) {
                    return false;
                }
                if ($xObj3.val() == "" && $xObj4.val() != "") {
                    alert("年が入力されていません");
                    csFocus($xObj);
                    return false;
                }

                $xObjfrom = ($xObj.val() + $xObj2.val());            
                $xObjto = ($xObj3.val() + $xObj4.val());
                if ($xObjfrom > $xObjto){
                    if ($xObjto != ""){
                        alert("コードの範囲指定が誤っています");
                        csFocus($xObj);
                        return false;
                    }
                }           
            } else {
                $xObj3.val("");
                $xObj4.val("");
            }
            break;
    }
    <%'名称：禁則チェック・全角文字数チェック '%>

    $xObj = $("#strAnkenName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
        return false;
    }

    $xObj = $("#strTantoName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj,20)) {
        return false;
    }

    <%'Kintone ID：数値チェック(4) '%>
    $xObj = $("#strKintoneID");
    cfValidateSQL_jQueryObj($xObj); {
        if (!cfValidateZenkakuLength_jQueryObj($xObj,4)){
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
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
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
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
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
'*  JS関数名    : asChangeAnkenKanriCodeMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asChangeAnkenKanriCodeMethod() {
    var xAnkenKanriCodeMethod = $("#idAnkenKanriCodeMethod input[name=lngAnkenKanriCodeMethod]:checked").val();
    switch (xAnkenKanriCodeMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
            //値指定
            $("#strAnkenNum_NenFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strAnkenNum_BangoFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strAnkenNum_NenTo").prop("disabled", true).addClass("txtDisabled");
            $("#strAnkenNum_BangoTo").prop("disabled", true).addClass("txtDisabled");
            $("#idAnkenKanriCodeText").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            //範囲指定
            $("#strAnkenNum_NenFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strAnkenNum_BangoFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strAnkenNum_NenTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strAnkenNum_BangoTo").prop("disabled", false).removeClass("txtDisabled");
            $("#idAnkenKanriCodeText").show();
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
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
        ,url        : "../tzf900/kensakuLoad_meisai.asp"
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
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("lngCurrentPage");
            apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidlngCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("hidstrAnkenNum_NenFrom");
            apMeisaiParameter.addFormDefById("hidstrAnkenNum_BangoFrom");
            apMeisaiParameter.addFormDefById("hidstrAnkenNum_NenTo");
            apMeisaiParameter.addFormDefById("hidstrAnkenNum_BangoTo");
            apMeisaiParameter.addFormDefById("hidlngAnkenKanriCodeMethod");
            apMeisaiParameter.addFormDefById("hidstrReleasePhase");
            apMeisaiParameter.addFormDefById("hidstrAnkenName");
            apMeisaiParameter.addFormDefById("hidstrTantoName");
            apMeisaiParameter.addFormDefById("hidstrKintoneID");
            apMeisaiParameter.addFormDefById("hidblnKaihatuOnly");
            apMeisaiParameter.addFormDefById("hidblnKetugouOnly");
            apMeisaiParameter.addFormDefById("hidblnTestOnly");
            apMeisaiParameter.addFormDefById("hidblnHonbanOnly");
            apMeisaiParameter.addFormDefById("lngPageHoukou");
            apMeisaiParameter.addFormDefById("lngRcdNumber");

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
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    <%'入力値を検証する '%>   
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidlngCurrentPage").val(1);
                $("#lngPageHoukou").val(0);
                break;
            case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                $("#hidlngCurrentPage").val($("#lngCurrentPage").val() - 1);
                $("#lngPageHoukou").val(2);
                break;
            case "lngCurrentPage":              <%'指定ページへ移動'%>
                $("#hidlngCurrentPage").val($("#lngCurrentPage").val());
                $("#lngPageHoukou").val(1);
                $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#lngCurrentPage").val()-2));
                break;
            case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                $("#hidlngCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
                $("#lngPageHoukou").val(1);
                break;
            case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
                $("#hidlngCurrentPage").val($("#hidMaxPage").val());
                $("#lngPageHoukou").val(1);
                $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#hidMaxPage").val()-2));
                break;
            case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
                $("#hidlngCurrentPage").val(1);
                $("#hidlngCurrentPage").val(1);
                $("#lngPageHoukou").val(0)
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
    xDataMap["lngDisplayCount"]         = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"]          = xDataMap["hidlngCurrentPage"];
    xDataMap["strAnkenNum_NenFrom"]     = xDataMap["hidstrAnkenNum_NenFrom"];
    xDataMap["strAnkenNum_BangoFrom"]   = xDataMap["hidstrAnkenNum_BangoFrom"];
    xDataMap["strAnkenNum_NenTo"]       = xDataMap["hidstrAnkenNum_NenTo"];
    xDataMap["strAnkenNum_BangoTo"]     = xDataMap["hidstrAnkenNum_BangoTo"];    
    xDataMap["lngAnkenKanriCodeMethod"] = xDataMap["hidlngAnkenKanriCodeMethod"];
    xDataMap["strReleasePhase"]         = xDataMap["hidstrReleasePhase"];
    xDataMap["strAnkenName"]            = xDataMap["hidstrAnkenName"];
    xDataMap["strTantoName"]            = xDataMap["hidstrTantoName"];
    xDataMap["lngKintoneID"]            = xDataMap["hidlngKintoneID"];
    xDataMap["blnKaihatuOnly"]          = xDataMap["hidblnKaihatuOnly"];
    xDataMap["blnKetugouOnly"]          = xDataMap["hidblnKetugouOnly"];
    xDataMap["blnTestOnly"]             = xDataMap["hidblnTestOnly"];
    xDataMap["blnHonbanOnly"]           = xDataMap["hidblnHonbanOnly"];
    xDataMap["lngPageHoukou"]           = xDataMap["lngPageHoukou"];
    xDataMap["lngRcdNumber"]            = xDataMap["lngRcdNumber"];

    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector    : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tzf900/kensakuLoad_meisai.asp"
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
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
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
        ,url        : "../tzf900/kensakuAjax_update.asp"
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
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupInsertLayer(xmode) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    //$("#divMeisai").hide();
    $("#divMain_SinkiOnly").hide();
    $("#divMain_Layer").hide(); 
    $("img[name=imgCmdUpdate]").hide();
    $("#hidlngShoriModeFlg").val("");
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    $("#divMain_SinkiOnly").show();
    <%'パラメータ取得 '%>
    $("#spanMessage_Insert").html("");
    if (xmode == <% cwStr(P_CON_SHORI_MODE_INSERT) %>) {
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngRegistMode"]   = <% cwStr(P_CON_SHORI_MODE_INSERT) %>
    xDataMap["lngCurrentPage"]  = $("#hidlngCurrentPage").val();
    xDataMap["lngMeisaiDisplayCount"]  = $("#hidlngMeisaiDisplayCount").val();
    asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
}

<%' 明細Div・レイヤ明細Divをクリア '%>
//$("#divMain_SinkiOnly").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asOpenPopupInsertLayer"
        ,url        : "../tzf900/kensakuAjax_registLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            apResultInsertLayer = json;
            switch (apResultInsertLayer.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    asChangeInputOrLabel(true);
                    asInitialize_Insert(false);
                    $("img[name=imgInsert_Layer]").show();
                    $("img[name=imgReset_Insert]").show();
                    $("img[name=imgUpdate_Layer]").hide();
                    $("img[name=imgDelete_Layer]").hide();
                    $("img[name=imgCopy_Layer]").hide();
                    $("#idMessageBlock_Regist").hide();
                    $("#hidlngShoriModeFlg").val(<% cwStr(P_CON_SHORI_MODE_INSERT) %>);
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    break;
            }
            asShowLayer("divInsertLayer");
            $("#divMain_Layer").show();
            $("#divInsertLayer").show();
            $("#divMain_SinkiOnly").show();
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
            $("#spanMessage_Insert").show();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopup_ResetInsertLayer
'*  機能概要    : 再表示ボタン押下時処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopup_ResetInsertLayer() {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_SinkiOnly").hide();
    $("#divMain_Layer").hide(); 
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    $("#divMain_SinkiOnly").show();
    $("#spanMessage_Insert").html("");
    <%'パラメータ取得 '%>
    var xDataMap = apResetRegistParameter.getDataMap();
    xDataMap["lngRegistMode"]   = <% cwStr(P_CON_REGIST_MODE_RESETINSERT) %> 
    asDebugShowMap(xDataMap, "asOpenPopup_ResetInsertLayer")

    <%' 明細Div・レイヤ明細Divをクリア '%>
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asOpenPopup_ResetInsertLayer"
            ,url        : "../tzf900/kensakuAjax_registLayer.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                apResultInsertLayer = json;
                switch (apResultInsertLayer.lngResultCode) {
                    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                        asInitialize_ResetInsert(false);
                        break;
                    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                        <%' エラー（リトライ可能） '%>
                        asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                        break;
                    default:
                        <%' エラー '%>
                        asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                        break;
                }
                asShowLayer("divInsertLayer");
                $("#divMain_Layer").show();
                $("#divInsertLayer").show();
                $("#divMain_SinkiOnly").show();
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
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
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUpdateLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)：リンク用
'*  引数        : 案件名:vAnkennum リリースフェーズ:vReleasephase
'*  備考        : 更新、削除
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
var apResultUpdatetLayer;
function asOpenPopupUpdateLayer(vAnkennum,vReleasephase) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_SinkiOnly").hide();
    $("#divMain_Layer").hide(); 
    $("img[name=imgCmdUpdate]").hide();
    $("#hidlngShoriModeFlg").val("");
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    $("#divMain_SinkiOnly").hide();
    $("#spanMessage_Insert").html("");
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngDisplayCount"]         =$("#lngMeisaiDisplayCount").val();
    xDataMap["lngCurrentPage"]          =$("#hidlngCurrentPage").val();
    xDataMap["strAnkenNumText_Layer"]   = vAnkennum;
    xDataMap["lngReleasePhase_Layer"]   = vReleasephase;
    xDataMap["lngRegistMode"]   = <% cwStr(P_CON_SHORI_MODE_UPDATE) %>
    asDebugShowMap(xDataMap, "asOpenPopupUpdateLayer")
<%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMeisai_Insert").html("");

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asOpenPopupUpdateLayer"
        ,url        : "../tzf900/kensakuAjax_registLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            apResultInsertLayer = json;
            switch (apResultInsertLayer.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    asChangeInputOrLabel(false);
                    asInitialize_Updata(false);
                    $("img[name=imgInsert_Layer]").hide();
                    $("img[name=imgUpdate_Layer]").show();
                    $("img[name=imgDelete_Layer]").show();
                    $("img[name=imgCopy_Layer]").show();
                    $("#idMessageBlock_Regist").hide();
                    $("#divMain_Layer").show();
                    $("#hidlngShoriModeFlg").val(<% cwStr(P_CON_SHORI_MODE_UPDATE) %>);
                    break;

                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    break;
            }
            asShowLayer("divInsertLayer");
            $("#divMain_Layer").show();
            $("#divInsertLayer").show();
            $("#divMain_SinkiOnly").hide();
        }
        ,error      : function(json, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
                asShowLayer("divInsertLayer");
            if (json.strResultMessage != ""){
                asShowMessage_Insert(json.strResultMessage);
            }else{
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            }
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
}

<%'
'************************************************************************
'*  JS関数名    : asChangeInputOrLabel
'*  機能概要    : 案件管理情報の表示切り替え
'*  引数        : vblnInput ： true 入力項目表示 / false ラベル表示
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asChangeInputOrLabel(vblnInput) {

    if (vblnInput){
        $("#strAnkenNumText_Layer").show();
        $("#lngReleasePhase_Layer").show();
        $("#strNyuryokuex").show();
        $("img[name=imgHissu_Icon]").show();
        $("#lblAnkenNumText_Layer").hide();
        $("#lblReleasePhase_Layer").hide();
    } else {
        $("#strAnkenNumText_Layer").hide();
        $("#lngReleasePhase_Layer").hide();
        $("#strNyuryokuex").hide();
        $("img[name=imgHissu_Icon]").hide();
        $("#lblAnkenNumText_Layer").show();
        $("#lblReleasePhase_Layer").show();
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_RegistLayer
'*  機能概要    : 入力検索条件を検証する(案件管理情報レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function afValidateInput_RegistLayer(xRegistmode) {
    var $xObj;
    var $xObj2;
    var xRegistmode;
    switch (xRegistmode){
        case "<% cwStr(P_CON_SHORI_MODE_INSERT) %>":
            <%'コード：必須チェック・案件NO・半角文字数チェック(6) '%>
            $xObj = $("#strAnkenNumText_Layer");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsBlank_jQueryObj($xObj, "案件No")) {
                return false;
            }
            if($xObj.val().length != 6){
                alert("「99_999」のフォーマットで入力して下さい。");
                return false;
            }              
            $xObj2 = $("#strAnkenNumText_Layer").val().substring(0,2);
            if(!$.isNumeric($xObj2)){
                alert("「99_999」のフォーマットで入力して下さい。");
                return false;
            }
            $xObj2 = $("#strAnkenNumText_Layer").val().substring(2,3);
            if($xObj2 != "_"){
                alert("「99_999」のフォーマットで入力して下さい。");
                return false;
            }
            $xObj2 = $("#strAnkenNumText_Layer").val().substring(3,6);
            if(!$.isNumeric($xObj2)){
                alert("「99_999」のフォーマットで入力して下さい。");
                return false;
            }

        case "<% cwStr(P_CON_SHORI_MODE_INSERT) %>":
        case "<% cwStr(P_CON_SHORI_MODE_UPDATE) %>":

            <%'コード：必須チェック・案件名・半角文字数チェック(100) '%>
                $xObj = $("#strAnkenName_Layer");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsBlank_jQueryObj($xObj, "案件名")) {
                return false;
            }
            if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
                return false;
            }

            <%'コード：必須チェック・主担当者名・半角文字数チェック(20) '%>
                $xObj = $("#strTantoName_Layer");
            if (!cfValidateIsBlank_jQueryObj($xObj, "主担当者名")) {
                return false;
            }
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateZenkakuLength_jQueryObj($xObj,20)) {
                return false;
            }

            <%'コード：必須チェック・KintoneID・全角文字数チェック(6) '%>
            $xObj = $("#strKintoneID_Layer");
            cfValidateSQL_jQueryObj($xObj); {
                if (!cfValidateZenkakuLength_jQueryObj($xObj,6)){
                }
            }
            $xObj = $("#lngAnkenHoshuKubun_Layer_0");
            if ($xObj.val() == ""){
                return false;
            }
            $xObj = $("#lngAnkenHoshuKubun_Layer_1");
            if ($xObj.val() == ""){
                return false;
            }

            $xObj = $("#lngHyoujyunKobetsuKubun_Layer_0");
            if ($xObj.val() == ""){
                return false;
            }
            $xObj = $("#lngHyoujyunKobetsuKubun_Layer_1");
            if ($xObj.val() == ""){
                return false;
            }

            <%'更新日付：日付妥当性チェック・大小比較チェック '%>
            var $xReleaseY = $("#Ketugou_Y");
            var $xReleaseM = $("#Ketugou_M");
            var $xReleaseD = $("#Ketugou_D");
            if ($xReleaseY.val() || $xReleaseM.val() || $xReleaseD.val()){
                if (!cfValidateIsDate_jQueryObj($xReleaseY, $xReleaseM, $xReleaseD)) {
                    return false;
                }
            }
            var $xReleaseY = $("#Test_Y");
            var $xReleaseM = $("#Test_M");
            var $xReleaseD = $("#Test_D");
            if ($xReleaseY.val() || $xReleaseM.val() || $xReleaseD.val()){
                if (!cfValidateIsDate_jQueryObj($xReleaseY, $xReleaseM, $xReleaseD)) {
                    return false;
                }
            }
            var $xReleaseY = $("#Demo_Y");
            var $xReleaseM = $("#Demo_M");
            var $xReleaseD = $("#Demo_D");
            if ($xReleaseY.val()|| $xReleaseM.val()|| $xReleaseD.val()){
                if (!cfValidateIsDate_jQueryObj($xReleaseY, $xReleaseM, $xReleaseD)) {
                    return false;
                }
            }
            var $xReleaseY = $("#Honban_Y");
            var $xReleaseM = $("#Honban_M");
            var $xReleaseD = $("#Honban_D");
            if ($xReleaseY.val() || $xReleaseM.val() || $xReleaseD.val()){
                if (!cfValidateIsDate_jQueryObj($xReleaseY, $xReleaseM, $xReleaseD)) {
                    return false;
                }
            }
        case "<% cwStr(P_CON_REGIST_MODE_RESETINSERT) %>":
            $xObj = $("#strSaisyuAnkenNum_Layer");
                if (!cfValidateIsNumeric_jQueryObj($xObj,"最終案件No")){
                    return false;
                }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_InsertLayer
'*  機能概要    : 登録処理（管理案件情報レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asInsert_InsertLayer() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apRegistParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    xDataMap["lngKensakuflg_toMap"]  = $("#lngKensakuflg").val();
    asDebugShowMap(xDataMap, "asInsert_InsertLayer");    
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name        : "asInsert_InsertLayer"
        ,url        : "../tzf900/kensakuAjax_insert.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divMain_SinkiOnly").hide();
                $("#divMain_Layer").hide();
                $("img[name=imgReset_Insert]").hide();
                $("img[name=imgInsert_Layer]").hide();
            cfConfirmClosePopup = function() {return true};
                if(json.lngKensakuflg == 1){
                    asReDisplay_MeisaiSearch_AfterRegist();
                }
            }
            asShowMessage_Insert(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_UpdataLayer
'*  機能概要    : 更新処理（管理案件情報レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asUpdate_UpdataLayer() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apRegistParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_UpdataLayer");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name        : "asUpdate_UpdataLayer"
        ,url        : "../tzf900/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
            <%'レイヤ内Divをクリア'%>
            $("#divMain_SinkiOnly").hide();
            $("#divMain_Layer").hide();                   
            cfConfirmClosePopup = function() {return true};
            asReDisplay_MeisaiSearch_AfterRegist()
        }
            asShowMessage_Insert(json.strResultMessage);
    }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
        <%' ajaxWait画面非表示化 '%>
        afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDelete_DelateLayer
'*  機能概要    : 削除処理（管理案件情報レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asDelete_DelateLayer() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apRegistParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asDelete_DelateLayer");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name        : "asDelete_DelateLayer"
        ,url        : "../tzf900/kensakuAjax_delete.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divMain_SinkiOnly").hide();
                $("#divMain_Layer").hide();
                $("img[name=imgCopy_Layer]").hide();
                $("img[name=imgDelete_Layer]").hide();
                $("img[name=imgUpdate_Layer]").hide();
                cfConfirmClosePopup = function() {return true};
                asReDisplay_MeisaiSearch_AfterRegist()
            }
            asShowMessage_Insert(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
        <%' ajaxWait画面非表示化 '%>
        afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : 案件管理情報レイヤレイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#strSaisyuAnkenNum_Layer").val(<% cwStr(P_CON_MAX_ANKEN_NUM) %>);
    $("#lblSaisyuAnkentuban").html(apResultInsertLayer.strSaisyuAnkentuban);
    $("#strAnkenNumText_Layer").val("");
    $("#lngReleasePhase_Layer").val("1");
    $("#strKintoneID_Layer").val("");
    $("#strAnkenName_Layer").val("");
    $("#strTantoName_Layer").val("");
    $("input[name=lngAnkenHoshuKubun_Layer]:eq(<% cwStr(P_CON_ANKENHOSHU_ANKEN) %>)").prop('checked',true);
    $("#strAnkenNaiyou_Layer").val("");
    $("input[name=lngHyoujyunKobetsuKubun_Layer]:eq(<% cwStr(P_CON_HYOUJYUNKOBETU_HYOUJYUN) %>)").prop('checked',true);
    $("#Ketugou_Y").val("");
    $("#Ketugou_M").val("");
    $("#Ketugou_D").val("");
    $("#Ketugou_W").html("");
    $("#Test_Y").val("");
    $("#Test_M").val("");
    $("#Test_D").val("");
    $("#Test_W").html("");
    $("#Demo_Y").val("");
    $("#Demo_M").val("");
    $("#Demo_D").val("");
    $("#Demo_W").html("");
    $("#Honban_Y").val("");
    $("#Honban_M").val("");
    $("#Honban_D").val("");
    $("#Honban_W").html("");
    asOpenPopup_ResetInsertLayer();
    $("#hidlngMeisaiDisplayCount_Layer").val($("#hidlngMeisaiDisplayCount").val());
    $("#hidlngRcdNumber_Layer").val($("#lngRcdNumber").val());
    $("#hidlngCurrentPage_Layer").val($("#hidlngCurrentPage").val());
    $("#hidlngPageHoukou_Layer").val($("#lngPageHoukou").val());
    $("img[name=imgReset_Insert]").show();
    $("img[name=imgCopy_Layer]").hide();
    $("img[name=imgDelete_Layer]").hide();
    $("img[name=imgUpdate_Layer]").hide();
}
<%'
'************************************************************************
'*  JS関数名    : asInitialize_ResetInsert
'*  機能概要    : 最終案件No再表示時の初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asInitialize_ResetInsert(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#lblSaisyuAnkentuban").html(apResultInsertLayer.strSaisyuAnkentuban);
}
    <%'
'************************************************************************
'*  JS関数名    : asInitialize_Updata
'*  機能概要    : 案件管理情報レイヤの表示初期化処理(リンク部分)
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asInitialize_Updata(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#lblAnkenNumText_Layer").html(apResultInsertLayer.strAnkenNumText_Layer);
    $("#hidlblAnkenNumText_Layer").val(apResultInsertLayer.strAnkenNumText_Layer);
    $("#lblReleasePhase_Layer").html(apResultInsertLayer.lngReleasePhase_Layer);
    $("#hidlblReleasePhase_Layer").val(apResultInsertLayer.lngReleasePhase_Layer);
    $("#strKintoneID_Layer").val(apResultInsertLayer.strKintoneID_Layer);
    $("#strAnkenName_Layer").val(apResultInsertLayer.strAnkenName_Layer);
    $("#strTantoName_Layer").val(apResultInsertLayer.strTantoName_Layer);
    $("#strAnkenNaiyou_Layer").val(apResultInsertLayer.strAnkenNaiyou_Layer);
    if (apResultInsertLayer.lngAnkenHoshuKubun_Layer == <% cwStr(P_CON_ANKENHOSHU_ANKEN) %> ) {
        $("input[name=lngAnkenHoshuKubun_Layer]:eq(<% cwStr(P_CON_ANKENHOSHU_ANKEN) %>)").prop('checked',true);
    } else {
        $("input[name=lngAnkenHoshuKubun_Layer]:eq(<% cwStr(P_CON_ANKENHOSHU_HOSHU) %>)").prop('checked',true);
    }
    $("#lngHyoujyunKobetsuKubun_Layer").val(apResultInsertLayer.lngHyoujyunKobetsuKubun_Layer);
    if (apResultInsertLayer.lngHyoujyunKobetsuKubun_Layer == <% cwStr(P_CON_HYOUJYUNKOBETU_HYOUJYUN) %> ) {
        $("input[name=lngHyoujyunKobetsuKubun_Layer]:eq(<% cwStr(P_CON_HYOUJYUNKOBETU_HYOUJYUN) %>)").prop('checked',true);
    } else {
        $("input[name=lngHyoujyunKobetsuKubun_Layer]:eq(<% cwStr(P_CON_HYOUJYUNKOBETU_KOBETU)%>)").prop('checked',true);
    }
    $("#Ketugou_Y").val(apResultInsertLayer.strKetugouDate.substring(0,4));
    $("#Ketugou_M").val(apResultInsertLayer.strKetugouDate.substring(5,7));
    $("#Ketugou_D").val(apResultInsertLayer.strKetugouDate.substring(8,10));
    $("#Test_Y").val(apResultInsertLayer.strTestDate.substring(0,4));
    $("#Test_M").val(apResultInsertLayer.strTestDate.substring(5,7));
    $("#Test_D").val(apResultInsertLayer.strTestDate.substring(8,10));
    $("#Demo_Y").val(apResultInsertLayer.strDemoDate.substring(0,4));
    $("#Demo_M").val(apResultInsertLayer.strDemoDate.substring(5,7));
    $("#Demo_D").val(apResultInsertLayer.strDemoDate.substring(8,10));
    $("#Honban_Y").val(apResultInsertLayer.strHonbanDate.substring(0,4));
    $("#Honban_M").val(apResultInsertLayer.strHonbanDate.substring(5,7));
    $("#Honban_D").val(apResultInsertLayer.strHonbanDate.substring(8,10));
    $("img[name=imgReset_Insert]").show();
    $("img[name=imgCopy_Layer]").hide();
    $("img[name=imgDelete_Layer]").show();
    $("img[name=imgUpdate_Layer]").show();
    $("#Ketugou_Y").change();
    $("#Test_Y").change();
    $("#Demo_Y").change();
    $("#Honban_Y").change();         
    $("#hidstrAnkenNum_NenFrom_Layer").val($("#hidstrAnkenNum_NenFrom").val());
    $("#hidstrAnkenNum_BangoFrom_Layer").val($("#hidstrAnkenNum_BangoFrom").val());
    $("#hidstrAnkenNum_NenTo_Layer").val($("#hidstrAnkenNum_NenTo").val());
    $("#hidstrAnkenNum_BangoTo_Layer").val($("#hidstrAnkenNum_BangoTo").val());
    $("#hidlngAnkenKanriCodeMethod_Layer").val($("#hidlngAnkenKanriCodeMethod").val());
    $("#hidstrReleasePhase_Layer").val($("#hidstrReleasePhase").val());
    $("#hidstrAnkenName_Layer").val($("#hidstrAnkenName").val());
    $("#hidstrTantoName_Layer").val($("#hidstrTantoName").val());
    $("#hidlngKintoneID_Layer").val($("#hidlngKintoneID").val());
    $("#hidblnKaihatuOnly_Layer").val($("#hidblnKaihatuOnly").val());
    $("#hidblnKetugouOnly_Layer").val($("#hidblnKetugouOnly").val());
    $("#hidblnTestOnly_Layer").val($("#hidblnTestOnly").val());
    $("#hidblnHonbanOnly_Layer").val($("#hidblnHonbanOnly").val());
    $("#hidlngMeisaiDisplayCount_Layer").val($("#hidlngMeisaiDisplayCount").val());
    $("#hidlngRcdNumber_Layer").val($("#lngRcdNumber").val());
    $("#hidlngCurrentPage_Layer").val($("#hidlngCurrentPage").val());
    $("#hidlngPageHoukou_Layer").val($("#lngPageHoukou").val());   
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_AnkenObj
'*  機能概要    : 案件管理情報レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asInitialize_AnkenObj(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#strAnkenNum_ObjLayer").html(apResultInsertLayer.strAnkenNumText_Layer);
    $("#lngReleasePhase_ObjLayer").html(apResultInsertLayer.lngReleasePhase_Layer);
    $("#strAnkenName_ObjLayer").html(apResultInsertLayer.strAnkenName_Layer);
}

<%
'******
'*----- 管理案件情報レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupAnkenObj
'*  機能概要    : 案件管理オブジェクト情報レイヤ表示(ajax)
'*  引数        : 案件名:vAnkennum リリースフェーズ:vReleasephase
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupAnkenObj(vAnkennum,vReleasephase) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%> 
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    $("#spanMessage_Insert").html("");
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngRegistMode"]   = <% cwStr(P_CON_SHORI_MODE_SETTEI) %>
    xDataMap["strAnkenNumText_Layer"]   = vAnkennum;
    xDataMap["lngReleasePhase_Layer"]   = vReleasephase;
    xDataMap["lngCurrentPage"]  = $("#hidlngCurrentPage").val();
    xDataMap["lngMeisaiDisplayCount"]  = $("#hidlngMeisaiDisplayCount").val();       

    asDebugShowMap(xDataMap, "asOpenPopupAnkenObj")

    <%' 明細Div・レイヤ明細Divをクリア '%>
    <%' Ajax実行 '%>
    csAspitLoad({
        selector    : "#divSetteiLayer"
        ,name       : "asOpenPopupAnkenObj"
        ,url        : "../tzf900/kensakuAjax_setteiLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOpenPopupAnkenObj_success
        ,error      : asOpenPopupAnkenObj_error
        ,complete   : asOpenPopupAnkenObj_complete
    });
}         
function asOpenPopupAnkenObj_success(responseText, textStatus, jqXHR) { // 正常系処理
    switch ($("#hidAnkenSetteiResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            asShowLayer("divSetteiLayer");
            $("#divObjMainHead").show();
            $("#divObjMain").show();      
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}
function asOpenPopupAnkenObj_error(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(jqXHR.responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOpenPopupAnkenObj_complete(responseText, textStatus, jqXHR) { // 共通後処理
    <%'ajaxWait画面非表示化'%>
    afAjaxWaitHide();
    $("#divObjMsg").show();
    $("#divObjMsgBlock").show();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_AnkenKanriObj
'*  機能概要    : 入力検索条件を検証する(案件管理オブジェクトレイヤ登録時)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function afValidateInput_AnkenKanriObj() {
    var xlngRecordCnt = $("#hidAddAnkenObjRecord").val() - 0;
    var $xObjName;
    var $xObjNaiyou;
    var $xObjKubun;
    for (var xIdx = 0; xIdx <= xlngRecordCnt ; xIdx++) {
        <%'名称：禁則チェック・全角文字数チェック(100) '%>
        $xObjName = $("#strObjName_ObjLayer" + xIdx);
        cfValidateSQL_jQueryObj($xObjName);
        if (!cfValidateZenkakuLength_jQueryObj($xObjName, 100)) {
            return false;
        }
        <%'名称：禁則チェック・全角文字数チェック(200)'%>
        $xObjNaiyou = $("#strHenkouNaiyou_ObjLayer" + xIdx);
        cfValidateSQL_jQueryObj($xObjNaiyou);
        if (!cfValidateZenkakuLength_jQueryObj($xObjNaiyou, 200)) {
            return false;
        }
        <%'入力項目によって必須となるチェック '%>
        $xObjKubun = $("#strObjKubun_ObjLayer" + xIdx);
        if($xObjName.val() != "" || $xObjNaiyou.val() != ""){
            if (!cfValidateIsBlank_jQueryObj($xObjKubun, "オブジェクト区分")) {
                return false;
            }
        }
        if($xObjKubun.val() != "" || $xObjNaiyou.val() != ""){
            if (!cfValidateIsBlank_jQueryObj($xObjName, "オブジェクト名")) {
                return false;
            }
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asUpdateAnkenObjRecord
'*  機能概要    : 案件管理オブジェクトの登録処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
var apResultInsertLayer;
function asUpdateAnkenObjRecord() {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    $("#spanMessage_Insert").html("");
    var xDataMap = apObjMeisaiParameter.getDataMap();
    for ( var xIdx = 0; xIdx <= Number($("#hidAddAnkenObjRecord").val()); xIdx++ ){
        xDataMap["lngRegistMode"]                        = <% cwStr(P_CON_SHORI_MODE_UPDATE) %>
        xDataMap["strAnkenNumText_Layer"]                = $("#hidstrAnkenNum_ObjLayer").val();
        xDataMap["lngReleasePhase_Layer"]                = $("#hidlngReleasePhase_ObjLayer").val();
        xDataMap["strObjKubun_ObjLayer" + xIdx]          = $("#strObjKubun_ObjLayer" + xIdx).val();
        xDataMap["strObjName_ObjLayer" + xIdx]           = afAjaxSearch_EscapeSJIS($("#strObjName_ObjLayer" + xIdx).val());
        xDataMap["blnSinkiKubun_ObjLayer" + xIdx]        = $("#blnSinkiKubun_ObjLayer" + xIdx).prop("checked") ? 1 : 0;
        xDataMap["strHenkouNaiyou_ObjLayer" + xIdx]      = afAjaxSearch_EscapeSJIS($("#strHenkouNaiyou_ObjLayer" + xIdx).val());
        xDataMap["hidChangeClickNum_" + xIdx]            = $("#hidChangeClickNum_" + xIdx).val();
        xDataMap["hidAddAnkenObjRecord"]                 = $("#hidAddAnkenObjRecord").val();
    }
    asDebugShowMap(xDataMap, "asUpdateAnkenObjRecord")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name        : "asUpdateAnkenObjRecord"
        ,url        : "../tzf900/kensakuAjax_setteiUpdateLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理        
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
            <%'レイヤ内Divをクリア'%>
            $("#divObjMainHead").hide();
            $("#divObjMain").hide();  
            cfConfirmClosePopup = function() {return true};
            }
        $("#hidlngCurrentPage_Layer").val($("#hidlngCurrentPage").val());
        $("#hidlngMeisaiDisplayCount_Layer").val($("#hidlngMeisaiDisplayCount").val());
        asShowMessage_InsertObj(json.strResultMessage);
        asReDisplay_MeisaiSearch_AfterRegist();  
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            <%End If%>
            <%'レイヤ内Divをクリア'%>
            $("#divObjMainHead").hide();
            $("#divObjMain").hide(); 
            }

        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asAddRow
'*  機能概要    : 行追加ボタン押下時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asAddRow(){
    var xRowNumber = Number($("#hidAddAnkenObjRecord").val()) + 1;
    var xNewRecordHtml;

    $("#hidAddAnkenObjRecord").val(xRowNumber);
    //行を追加
    xNewRecordHtml = '<tr id="lngRecordIdNum_' + xRowNumber + '">'
        + ' <td class="cell_field" width="100px">'
        + ' <select id="strObjKubun_ObjLayer' + xRowNumber + '" class="selNum10">'
        + ' <option value=""></option> '
    xNewRecordHtml += $("#hidarrObjKubunSelectHtml").val();
    xNewRecordHtml += + ' </select>'
        + ' </td>'
        + ' <td class="cell_field" width="26px">'
        + '    <input type="text" id="strObjName_ObjLayer' + xRowNumber + '" class="" size ="46" maxlength="100"'
        + '    value="<%cwStr(apstrObjName_ObjLayer)%>" />'
        + ' </td>'
        + ' <td class="cell_field cell_center" width="55px">'
        + ' <label for="blnSinkiKubun_ObjLayer">'
        + '    <input type="checkbox" id="blnSinkiKubun_ObjLayer' + xRowNumber + '" value="1" <% cwStr(cfIIf(aplngSinkiTourokuflg_ObjLayer, "checked", "")) %> />'
        + ' </label>'
        + ' </td>'
        + ' <td class="cell_field" nowrap width="200px">'
        + '    <input type ="text" id="strHenkouNaiyou_ObjLayer' + xRowNumber + '" class="txtName" maxlength="100"'
        + '    value="<%cwStr(apstrHenkouNaiyou_ObjLayer)%>" />'
        + ' </td>'
        + ' <td class="cell_field" width="55px">'
        + '    <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE2) %>" name ="imgDeleteRecord_ObjLayer" alt="削除" title="削除" class="img_button" onclick="asDeleteRecordRow(' + xRowNumber + ')">'
        + ' </td>'
        + '  <input type="hidden" id="hidChangeClickNum_' + xRowNumber + '" value="1"/> '
        + '  <input type="hidden" id="hidRecordNum" value="' + xRowNumber + '"/>'
        + '</tr>'         
    $('#idTblAnkenObjRegist').append(xNewRecordHtml);        
}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerdeleteRow
'*  機能概要    : 行削除ボタン処理
'*  引数        : vNum            :削除行
'*  備考        : 処理は非表示
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asDeleteRecordRow(vNum){
    $("#hidChangeClickNum_" + vNum + "").val(0);
    $("#lngRecordIdNum_" + vNum + "").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch_AfterRegist
'*  機能概要    : 明細再表示処理（登録・更新・削除後）
'*  引数        : json ：処理結果JSON
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asReDisplay_MeisaiSearch_AfterRegist() {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    //検索パラメーターから必要項目は取ってこれるから明細での情報だけ持ってくる
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngDisplayCount"]                 = $("#hidlngMeisaiDisplayCount_Layer").val();
    xDataMap["lngCurrentPage"]                  = $("#hidlngCurrentPage_Layer").val();
    xDataMap["lngRcdNumber"]                    = ($("#lngMeisaiDisplayCount").val() - 0) * ($("#hidlngCurrentPage_Layer").val() - 2);
    xDataMap["lngPageHoukou"]                   = 1
                                                    
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch_AfterRegist");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch_AfterRegist"
        ,url        : "../tzf900/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    $(window).scrollTop(0);
    afAjaxWaitHide();
    $("img[name=imgReset_Insert]").hide();
    $("img[name=imgCopy_Layer]").hide();
    $("img[name=imgDelete_Layer]").hide();
    $("img[name=imgUpdate_Layer]").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_InsertObj
'*  機能概要    : 指定メッセージを表示する(案件管理オブジェクト用)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
function asShowMessage_InsertObj(vMessage) {
    $("#divObjMsg").html(vMessage);
    $("#divObjMsgBlock").show();
    $(window).scrollTop(0);
    afAjaxWaitHide();
    $("img[name=imgUpdate_ObjLayer]").hide();
}

// -->
</script>
<%
End Sub
%>
