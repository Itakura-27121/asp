<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", agblnDebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
        Call csIncludeTenpoSelectHeader_Param("lngTenpoCopy", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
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
var apUpdateDateFrom;
var apUpdateDateTo;
var apRangeDateFrom;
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
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();
    
    <%
    '---------------------------------------------------'
    ' ウィンドウリサイズイベントに処理をバインド        '
    '---------------------------------------------------'
    %>
    $(window).resize(function() {
        if (apResizeTimer !== false) {
            clearTimeout(apResizeTimer);
        }
        apResizeTimer = setTimeout(function() {
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
        }, 200);
    });
    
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
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgRegist_Insert":    <%'『登録』（登録レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Regist(<% cwStr(P_CON_REGIST_MODE_INSERT)%>)) {
                break;
            }
            if (!confirm(MSG_COMF002)) {
                break;
            }
            
            <%'登録実行 '%>
            asInsert_Insert();
            break;
        case "imgRegist_Update":    <%'『更新』（登録レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Regist(<% cwStr(P_CON_REGIST_MODE_UPDATE)%>)) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            
            <%'更新実行 '%>
            asInsert_Insert();
            break;
        case "imgRegist_Copy":    <%'『更新』（登録レイヤ・ボタン） '%>
            <%'複写画面を表示 '%>
            asOpenCopyLayer();
            break;
        case "imgReset_Insert": <%' 『入力リセット』（新規登録レイヤ・ボタン） '%>
            if (confirm(MSG_COMF010)) {
                asOpenRegistLayer($("#lngTenpoCode").val(),$("#strTenpoName").val(),1) ;
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%
    '---------------------------------------------------'
    ' ページ移動時確認関数の上書き                      '
    '---------------------------------------------------'
    %>
    cfConfirmForPageClosing = function() {
        if (apblnModified) {
            if (!confirm(MSG_COMF010)) {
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
    
    
    <%
    '---------------------------------------------------'
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>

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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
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
    asToggleDivKensaku(true);
    if (!vResetFlg) {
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function afValidateInput(){
    
    <%'店舗：必須チェック '%>
    if ($("#lngTenpo").val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, '店舗'));
        return false;
    }

    <%'備考：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strBiko");
    cfValidateSQL_jQueryObj($xObj);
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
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
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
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
        ,url        : "../tmfk90/kensakuLoad_meisai.asp"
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
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("intPageHoukou");
        apMeisaiParameter.addFormDefById("lngRcdNumber");
        apMeisaiParameter.addFormDefById("lngTenpo");
        apMeisaiParameter.addFormDefById("strBiko");
        apMeisaiParameter.addFormDefById("lngSetteiUmu");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("idSelect_Common_KitenDay");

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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            $("#intPageHoukou").val(0);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            $("#intPageHoukou").val(2);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            $("#intPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#lngCurrentPage").val()-2));        
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>            
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            $("#intPageHoukou").val(1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            $("#intPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#hidMaxPage").val()-2));
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
            $("#intPageHoukou").val(0);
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
        ,url        : "../tmfk90/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%
'******
'*----- 登録レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : 登録レイヤの表示初期化処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asInitialize_Insert() {
        <%'ParameterObj取得'%>
        apInsertParameter = cfCreateParameterObj("frmInsert");
        
        <%'閉じる前の確認要求(共通関数を上書き) '%>
        cfConfirmClosePopup = function() {
            var xFlgModify = false;
            if ($("#lngFlgModify").val() !== cfConfirmClosePopup.lngFlgModify) {
                xFlgModify = true;
            }
            if (xFlgModify) {
                if (!confirm(MSG_COMF010)) {
                    return false;
                }
            }
            cfConfirmClosePopup = function() {return true};
            return true;
        };
        cfConfirmClosePopup.lngFlgModify = $("#lngFlgModify").val();
}
<%'
'************************************************************************
'*  JS関数名    : asSetFlgModify
'*  機能概要    : 編集フラグのセット
'*  引数        : vInputType : 処理判定 vObj:入力項目ID　vValue：画面表示時の値
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asSetFlgModify(vInputType, vObj, vValue) {
    switch  (vInputType) {
        case 1: //備考・表示順テキスト
            if (!(vValue ==  $("#" + vObj).val())){
                $("#lngFlgModify").val(1);
            }
            break;
        case 2: //削除チェックボックス・行追加ボタン
            $("#lngFlgModify").val(1);
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Regist
'*  機能概要    : 入力検索条件を検証する(登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function afValidateInput_Regist(vRegistMode) {
    var xBikoRowNumber = Number($("#hidBikoRowNumber").val());
    
    var xRegistRowCount = 0
    for ( var xIdx = 0; xIdx <= xBikoRowNumber; xIdx++ ){
        //削除対象以外をチェック
        if ($("#lngDelete_Regist" + xIdx).prop("checked") == false){
            var $xObj;
            <%'備考：必須チェック・禁則チェック・全角文字数チェック(50) '%>
            $xObj = $("#strBiko_Regist" + xIdx);
            if (!cfValidateIsBlank_jQueryObj($xObj, "備考")) {
                return false;
            }
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
                return false;
            }
            <%'表示順：必須チェック・コードチェック・半角文字数チェック(2)・重複不可チェック'%>
            $xObj = $("#lngHyojijun_Regist" + xIdx);
            if (!cfValidateIsBlank_jQueryObj($xObj, "表示順")) {
                return false;
            }
            if (!cfValidateIsCode_jQueryObj($xObj)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 2)) {
                return false;
            }
            for ( var xIdxCheck = 0; xIdxCheck < xIdx; xIdxCheck++ ){
                if (($xObj).val() == $("#lngHyojijun_Regist" + xIdxCheck).val()) {
                    alert("異なる表示順を入力してください");
                    csFocus($xObj);
                    return false;
                }
            }
            xRegistRowCount = xRegistRowCount + 1
        }

    }
    if (vRegistMode != <% cwStr(P_CON_REGIST_MODE_UPDATE)%>){
        if (xRegistRowCount == 0){
            alert("備考を1件以上入力してください");
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_Insert
'*  機能概要    : 登録・更新処理（登録レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asInsert_Insert() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apInsertParameter.getDataMap();
    for ( var xIdx = 0; xIdx <= Number($("#hidBikoRowNumber").val()); xIdx++ ){
        xDataMap["strBiko_Regist" + xIdx]     = afAjaxSearch_EscapeSJIS($("#strBiko_Regist" + xIdx).val());
        xDataMap["lngHyojijun_Regist" + xIdx] = $("#lngHyojijun_Regist" + xIdx).val();
        xDataMap["blnDelete_Regist" + xIdx]   = ($("#lngDelete_Regist" + xIdx).prop("checked"));
    }
    
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asInsert_Insert");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
         name       : "asInsert_Insert"
        ,url        : "../tmfk90/kensakuAjax_regist.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divMain_Insert").hide();
                cfConfirmClosePopup = function() {return true};
            }
            asShowMessage_Insert(json.strResultMessage);
            asMeisaiSearch()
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
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenRegistLayer
'*  機能概要    : 登録レイヤ表示
'*  引数        : vTenpoCode：店舗CD　vTenpoName：店舗名称
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asOpenRegistLayer(vTenpoCode,vTenpoName,vResetFlag) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divInsertLayer").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngTenpoCode"]     = vTenpoCode;
    xDataMap["strTenpoName"]     = afAjaxSearch_EscapeSJIS(vTenpoName);
    xDataMap["lngResetFlag"]     = vResetFlag
    xDataMap["lngRegistMode_ForReset"]    = $("#lngRegistMode").val()
    asDebugShowMap(xDataMap, "asOpenRegistLayer")
    <%' 明細Divをクリア '%>
    $("#divMain_Insert").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Insert"
        ,name       : "asOpenRegistLayer"
        ,url        : "../tmfk90/kensakuLoad_registLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOpenRegistLayer_success
        ,error      : asOpenRegistLayer_error
        ,complete   : asOpenRegistLayer_complete
    });
}
function asOpenRegistLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidRegistResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divInsertLayer").show();
            //登録モードによる表示切り替え
            asDisplyByRegistMode($("#lngRegistMode").val() - 0)
            $("#divMain_Insert").show();
            $("#idMessageBlock_Insert").hide();
            asShowLayer("divInsertLayer");
            asInitialize_Insert();
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            $("#spanMessage_Insert").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            $("#divMain_Insert").hide();
            $("#idMessageBlock_Insert").show();
            $("#divTitleBikoRegist").show();
            $("#divTitleBikoRegistCopy").hide();
            asShowLayer("divInsertLayer");
            break;
        default:
            <%' エラー '%>
            $("#spanMessage_Insert").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#divMain_Insert").hide();
            $("#idMessageBlock_Insert").show();
            $("#divTitleBikoRegist").show();
            $("#divTitleBikoRegistCopy").hide();
            asShowLayer("divInsertLayer");
            break;
    }
}
function asOpenRegistLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMain_Insert").html(responseText);
    $("#divMain_Insert").show();
    <%End If%>
    $("#spanMessage_Insert").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    $("#divMain_Insert").hide();
    $("#idMessageBlock_Insert").show();
    asShowLayer("divInsertLayer");
    }
function asOpenRegistLayer_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asDisplyByRegistMode
'*  機能概要    : 登録モードによる表示切り替え
'*  引数        : vRegistMode：登録モード
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asDisplyByRegistMode(vRegistMode){
    
    switch (vRegistMode) {
        case <% cwStr(P_CON_REGIST_MODE_INSERT) %>:
            //ボタンの表示
            $("#imgRegist_Insert").show();
            $("#imgRegist_Update").hide();
            $("#imgRegist_Copy").hide();
            //タイトルの表示
            $("#divTitleBikoRegist").show();
            $("#divTitleBikoRegistCopy").hide();
            //店舗部の表示
            $("#divTenpoName").show();
            $("#divTenpoNameCopy").hide();
            break;
        case <% cwStr(P_CON_REGIST_MODE_UPDATE) %>:
            //ボタンの表示
            $("#imgRegist_Insert").hide();
            $("#imgRegist_Update").show();
            $("#imgRegist_Copy").show();
            //タイトルの表示
            $("#divTitleBikoRegist").show();
            $("#divTitleBikoRegistCopy").hide();
            //店舗部の表示
            $("#divTenpoName").show();
            $("#divTenpoNameCopy").hide();
            break;
        case <% cwStr(P_CON_REGIST_MODE_COPY) %>:
            //ボタンの表示
            $("#imgRegist_Insert").show();
            $("#imgRegist_Update").hide();
            $("#imgRegist_Copy").hide();
            //タイトルの表示
            $("#divTitleBikoRegist").hide();
            $("#divTitleBikoRegistCopy").show();
            //店舗部の表示
            $("#divTenpoName").hide();
            $("#divTenpoNameCopy").show();
            //店舗セレクトロード
            cfLoadSelect_lngTenpoCopy()
            break;
    }
    
}
<%'
'************************************************************************
'*  JS関数名    : asOpenCopyLayer
'*  機能概要    : 複写登録レイヤ表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asOpenCopyLayer(){
    asDisplyByRegistMode(<% cwStr(P_CON_REGIST_MODE_COPY) %>)
    $("#lngRegistMode").val(<% cwStr(P_CON_REGIST_MODE_COPY) %>)
}

<%'
'************************************************************************
'*  JS関数名    : asRowDisabled
'*  機能概要    : 削除ボタン押下時のDisabled制御
'*  引数        : vRowNumber:対象行  vblnChecked:チェックON,OFF
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asRowDisabled(vRowNumber, vblnChecked){
    $("#strBiko_Regist" + vRowNumber).prop("disabled", vblnChecked)
    $("#lngHyojijun_Regist" + vRowNumber).prop("disabled", vblnChecked)
    
}
<%'
'************************************************************************
'*  JS関数名    : asAddRow
'*  機能概要    : 行追加ボタン押下時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
function asAddRow(){
    var xRowNumber = Number($("#hidBikoRowNumber").val()) + 1;
    $("#hidBikoRowNumber").val(xRowNumber);

    //行を追加
    $('#idTblBikoRegist').append(''
        + '<tr>'
        + '    <td class="cell_field">'
        + '        <input type="text" id="strBiko_Regist' + xRowNumber + '" class="txtName" maxlength="50" />'
        + '    </td>'
        + '    <td class="cell_field" style="text-align :center">'
        + '        <input type="text" id="lngHyojijun_Regist' + xRowNumber + '" class="txtHyojijyun" maxlength="2"/>'
        + '    </td>'
        + '    <td class="cell_field" style="text-align :center">'
        + '        <input type="checkbox" id="lngDelete_Regist' + xRowNumber + '" onclick="asRowDisabled(' + xRowNumber + ',this.checked)"/>'
        + '    </td>'
        + '</tr>'
    );
}
// -->
</script>
<%
End Sub
%>
