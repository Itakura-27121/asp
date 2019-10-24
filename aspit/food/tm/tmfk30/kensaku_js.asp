<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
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
var apKigyoKihonParameter;
var apGyotaiTenpoParameter;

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
    apKensakuParameter = cfCreateParameterObj("frmKensakuLayer");
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();
    apKigyoKihonParameter = cfCreateParameterObj("frmKigyoKihonSettei");
    apGyotaiTenpoParameter = cfCreateParameterObj("frmGyotaiTenpoSettei");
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
        case "imgCmdShowKensakuLayer":    <%'『時間帯設定』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'検索レイヤ表示 '%>
            asOpenPopupKensakuLayer();
            break;

        case "imgCmdUpdate":                <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            if ($("#lngSetteiTani").val()=="<%cwStr(P_CON_SETTTEITANI_KIGYO)%>"){
                <%'企業基本設定 入力値を検証する'%>
                if (!afValidateInput_KigyoKihonSettei()) {
                    break;
                }
                if (!confirm(MSG_COMF003)) {
                    break;
                }
                <%'更新実行 '%>
                asUpdateKigyoKihonSettei()

            } else {
                <%'業態or店舗設定 入力値を検証する'%>
                if (!afValidateInput_GyotaiTenpoSettei()) {
                    break;
                }
                if (!confirm(MSG_COMF003)) {
                    break;
                }
                <%'更新実行 '%>
                asUpdateGyotaiTenpoSettei()
            }
            break;

        case "imgCmdDelete":                <%'『削除』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            if (!confirm(MSG_COMF004)) {
                break;
            }   
            <%'削除実行 '%>
            asDeleteGyotaiTenpoSettei()
            break;

        case "imgSearch_Kensaku":           <%' 『検索』（検索レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Kensaku()) {
                break;
            }
            <%'検索処理実行 '%>
            asMeisaiSearch();
            break;

        case "imgSearch_Reset":             <%' 『クリア』（検索レイヤ・ボタン） '%>
            //if (confirm(MSG_COMF016)) {
                asInitialize_Kensaku(true);
            //}
            break;

        case "imgKigyoKihonSettei_Reset":   <%' 『入力リセット』（企業基本設定画面・ボタン） '%>
            //if (confirm(MSG_COMF016)) {
                asInitialize_KigyoKihonSettei(true);
            //}
            break;
            case "imgGyotaiTenpoSettei_Reset":   <%' 『入力リセット』（業態設定店舗画面・ボタン） '%>
            //if (confirm(MSG_COMF016)) {
                asInitialize_GyotaiTenpoSettei(true);
            //}
                break;

        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $("#idTenpoCodeShiteiMethod input[name=lngTenpoCodeShiteiMethod]").click(asChangeTenpoCodeShiteiMethod);

    <%'表示初期化処理 '%>
    <%If apblnKigyoKihonSetteiFlag = True Then%>
        asInitialize_Kensaku(false)
    <%Else%>
        asInitialize_KigyoKihonSettei(false)
    <%End If%>
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Kensaku
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asInitialize_Kensaku(vResetFlg) {

    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensakuLayer.reset();
    }
    asChangeTenpoCodeShiteiMethod();
    //$("#divKigyoKihonSettei").hide();
    asShowLayer("divKensakuLayer");

    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdShowKensakuLayer]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupKensakuLayer
'*  機能概要    : 検索レイヤ表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asOpenPopupKensakuLayer() {
    <% If apblnIsTenpo = False Then %>
    asInitialize_Kensaku(true)
    <% End If %>
    $("#idKensakuArea_MeisaiWrapper").hide();
    asShowLayer("divKensakuLayer") 
}

<%'
'************************************************************************
'*  JS関数名    : asChangeTenpoCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeTenpoCodeShiteiMethod() {

    var xTenpoCodeShiteiMethod = $("#idTenpoCodeShiteiMethod input[name=lngTenpoCodeShiteiMethod]:checked").val();
    switch (xTenpoCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
            //値指定
            $("#strTenpoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strTenpoCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#idTenpoCodeText").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strTenpoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strTenpoCodeTo").prop("disabled", false).removeClass("txtDisabled");
            $("#idTenpoCodeText").show();
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Kensaku
'*  機能概要    : 入力検索条件を検証する(検索レイヤ検索時)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>

function afValidateInput_Kensaku(){
    
    <%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idTenpoCodeShiteiMethod input[name=lngTenpoCodeShiteiMethod]:checked").val();
    switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
            $xObj = $("#strTenpoCodeFrom");
            $xObj2 = $("#strTenpoCodeTo");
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
                    if ($xObj.val() - 0 > $xObj2.val() - 0) {
                        alert("コードの範囲指定が誤っています");
                        $xObj.focus();
                        return false;
                    }
                }
            } else {
                $xObj2.val("");
            }
            break;
    }
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strTenpoName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#idKensakuArea_MeisaiWrapper").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    $("#hidCurrentPage_kensaku").val("");
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#idKensakuArea_MeisaiWrapper").html("");
    
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#idKensakuArea_MeisaiWrapper"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfk30/kensakuAjax_KensakuLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult_Kensaku").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#idKensakuArea_MeisaiWrapper").show();
            $("#idCommonMessageBlock_Kensaku").hide();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("intCurrentPage_kensaku");
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount_kensaku");
            apMeisaiParameter.addFormDefById("intPageHoukou_kensaku");
            apMeisaiParameter.addFormDefById("lngRcdNumber_kensaku");
            apMeisaiParameter.addFormDefById("lngRecordCnt_kensaku");
            apMeisaiParameter.addFormDefById("hidCurrentPage_kensaku");
            apMeisaiParameter.addFormDefById("hidMaxPage_kensaku");
            apMeisaiParameter.addFormDefById("strSourceId_kensaku");
            apMeisaiParameter.addFormDefById("hidlngOrderBy");
            apMeisaiParameter.addFormDefById("hidstrTenpoCodeFrom");
            apMeisaiParameter.addFormDefById("hidstrTenpoCodeTo");
            apMeisaiParameter.addFormDefById("hidlngTenpoCodeShiteiMethod");
            apMeisaiParameter.addFormDefById("hidstrTenpoName");
            apMeisaiParameter.addFormDefById("hidlngTenpoNameShiteiMethod");
            apMeisaiParameter.addFormDefById("hidlngSetteiUmu");
            apMeisaiParameter.addFormDefById("hidKitenDay");
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_Kensaku("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Kensaku("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Kensaku("<% Response.Write MSG_ERR057 %>");
            break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Kensaku("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_kensaku
'*  機能概要    : 検索明細再表示処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asReDisplay_kensaku(vObj) {
    if (vObj != undefined) {
        $("#strSourceId_kensaku").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev_kensaku":    <%'前ページに戻る'%>
                $("#hidCurrentPage_kensaku").val($("#intCurrentPage_kensaku").val() - 1);
                $("#intPageHoukou_kensaku").val(2);
                break;
            case "intCurrentPage_kensaku":              <%'指定ページへ移動'%>
                $("#hidCurrentPage_kensaku").val($("#intCurrentPage_kensaku").val());
                $("#intPageHoukou_kensaku").val(1);
                $("#lngRcdNumber_kensaku").val(($("#intMeisaiDisplayCount_kensaku").val() - 0) * ($("#intCurrentPage_kensaku").val()-2));
                break;
            case "imgPageNext_kensaku":    <%'次ページに進む'%>
                $("#hidCurrentPage_kensaku").val($("#intCurrentPage_kensaku").val() - 0 + 1);
                $("#intPageHoukou_kensaku").val(1);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#idKensakuArea_MeisaiWrapper").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intDisplayCount_kensaku"]     = xDataMap["intMeisaiDisplayCount_kensaku"];
    xDataMap["intCurrentPage_kensaku"]      = xDataMap["hidCurrentPage_kensaku"];
    xDataMap["lngOrderBy"]                  = xDataMap["hidlngOrderBy"];
    xDataMap["strTenpoCodeFrom"]            = xDataMap["hidstrTenpoCodeFrom"];
    xDataMap["strTenpoCodeTo"]              = xDataMap["hidstrTenpoCodeTo"];
    xDataMap["lngTenpoCodeShiteiMethod"]    = xDataMap["hidlngTenpoCodeShiteiMethod"];
    xDataMap["strTenpoName"]                = xDataMap["hidstrTenpoName"];
    xDataMap["lngTenpoNameShiteiMethod"]    = xDataMap["hidlngTenpoNameShiteiMethod"];
    xDataMap["lngSetteiUmu"]                = xDataMap["hidlngSetteiUmu"];
    asDebugShowMap(xDataMap, "asReDisplay_kensaku")
    <%' 明細Divをクリア '%>
    $("#idKensakuArea_MeisaiWrapper").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#idKensakuArea_MeisaiWrapper"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfk30/kensakuAjax_KensakuLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Kensaku
'*  機能概要    : 指定メッセージを表示する（検索レイヤ）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asShowMessage_Kensaku(vMessage) {
    $("#spanJyokenMessage_Kensaku").html(vMessage);
    $("#idCommonMessageBlock_Kensaku").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : afOnClickLink_kensaku
'*  機能概要    : 検索レイヤ明細のリンク押下時処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afOnClickLink_kensaku(vGyotaiCode,vTenpoCode,vName) {

    if ((vGyotaiCode=='0') && (vTenpoCode=='0')){
        asShowKigyoKihonSettei()
    } else {
        asShowGyotaiTenpoSettei(vGyotaiCode,vTenpoCode,vName)
    }
}

<%'
'************************************************************************
'*  JS関数名    : asShowKigyoKihonSettei
'*  機能概要    : 検索レイヤ明細のリンク押下時処理
'*  引数        : 
'*  備考        : 企業基本設定リンク押下時
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asShowKigyoKihonSettei() {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asShowKigyoKihonSettei")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "afShowKigyoKihonSettei"
        ,url        : "../tmfk30/kensakuAjax_kigyoKihonSettei.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asShowKigyoKihonSettei_success
        ,error      : asShowKigyoKihonSettei_error
        ,complete   : asShowKigyoKihonSettei_complete
    });
}
function asShowKigyoKihonSettei_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult_KigyoKihonSettei").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("#divKigyoKihonSettei").show();
            $("#idCommonMessageBlock").hide();
            <%'コマンドボタンの表示制御 '%>
            <% If apblnIsTenpo = False Then %>
                $("img[name=imgCmdUpdate]").show();
            <% End If%>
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
function asShowKigyoKihonSettei_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asShowKigyoKihonSettei_complete(responseText, textStatus, jqXHR) {
    <%' 検索レイヤ非表示化 '%>
    cfClosePopup();
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}
    
<%'
'************************************************************************
'*  JS関数名    : asShowGyotaiTenpoSettei
'*  機能概要    : 検索レイヤ明細のリンク押下時処理
'*  引数        : vGyotaiCode : 業態CD
'*  　　        : vTenpoCode  : 店舗CD
'*  備考        : 業態リンク or 店舗リンク押下時
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asShowGyotaiTenpoSettei(vGyotaiCode,vTenpoCode,vName) {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngGyotaiCode"] = vGyotaiCode
    xDataMap["lngTenpoCode"]  = vTenpoCode
    xDataMap["strGyotaiTenpoName"]  = afAjaxSearch_EscapeSJIS(vName)
    asDebugShowMap(xDataMap, "asShowGyotaiTenpoSettei")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asShowGyotaiTenpoSettei"
        ,url        : "../tmfk30/kensakuAjax_gyotaiTenpoSettei.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asShowGyotaiTenpoSettei_success
        ,error      : asShowKigyoKihonSettei_error
        ,complete   : asShowKigyoKihonSettei_complete
    });
}
function asShowGyotaiTenpoSettei_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult_GyotaiTenpoSettei").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("#idCommonMessageBlock").hide();
            <%'コマンドボタンの表示制御 '%>
            <% If apblnIsTenpo = False Then %>
                $("img[name=imgCmdUpdate]").show();
                if ($("#lngGyotaiTenpoRecordUmu").val() == 1){
                    $("img[name=imgCmdDelete]").show();
                }
            <% Else%>
                if ($("#lngSetteiTani").val() == "<% cwStr(P_CON_SETTTEITANI_TENPO) %>"){
                    $("img[name=imgCmdUpdate]").show();
                    
                    if ($("#lngGyotaiTenpoRecordUmu").val() == 1){
                        $("img[name=imgCmdDelete]").show();
                    }
                }
            <% End If%>
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apGyotaiTenpoParameter.initialize();
            apGyotaiTenpoParameter.addFormDefById("lngGyotaiCode");
            apGyotaiTenpoParameter.addFormDefById("lngTenpoCode");
            apGyotaiTenpoParameter.addFormDefById("lngSetteiTani");
            apGyotaiTenpoParameter.addFormDefById("lngGyotaiTenpoRecordUmu");
            var xlngRecordCnt = 9;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apGyotaiTenpoParameter.addFormDefById("strJikantaiName_" + xIdx);
                apGyotaiTenpoParameter.addFormDefById("lngJikantaiFlag_GyoutaiTenpo_" + xIdx)
                apGyotaiTenpoParameter.addFormDefById("hidJikantaiFlag_GyoutaiTenpo_Old_" + xIdx);
            }
            asConsoleLog("明細ParameterObjの初期化完了");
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










<%
'******
'*----- 企業基本設定画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_KigyoKihonSettei
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 企業基本設定画面
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asInitialize_KigyoKihonSettei(vResetFlg) {
    document.frmKigyoKihonSettei.reset();
    $("#divKigyoKihonSettei").show();

    if (!vResetFlg) {

        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdUpdate]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}
<%'
'************************************************************************
'*  JS関数名    : afValidateInput_KigyoKihonSettei
'*  機能概要    : 入力チェック
'*  引数        : 
'*  備考        : 企業基本設定画面
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afValidateInput_KigyoKihonSettei(){
    var xlngRecordCnt = 9
    var $xObj;
    var xNyuryokuFlag
    var xNyuryokuFlagAll = false;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'全項目未入力かどうかチェック'%>
        xNyuryokuFlag = true;
        if ($("#strJikantaiName_" + xIdx).val()==""){
            if ($("#intStartTimeH_" + xIdx).val()=="NOSELECT"){
                if ($("#intStartTimeM_" + xIdx).val()=="NOSELECT"){
                    if ($("#intEndTimeH_" + xIdx).val()=="NOSELECT"){
                        if ($("#intEndTimeM_" + xIdx).val()=="NOSELECT"){
                            xNyuryokuFlag = false;
                        }
                    }
                }
            }
        }
        <%'いづれかひとつでも入力があれば全項目必須チェック'%>
        if (xNyuryokuFlag == true) {
            $xObj = $("#strJikantaiName_" + xIdx);
            if (!cfValidateIsBlank_jQueryObj($xObj, "生産時間帯名称")) {
                return false;
            }
            <%'名称：禁則チェック・全角文字数チェック(16) '%>
            if (!cfValidateZenkakuLength_jQueryObj($xObj, 16)) {
                return false;
            }
            $xObj = $("#intStartTimeH_" + xIdx);
            if (!cfValidateSelected_jQueryObj($xObj,"開始時刻","NOSELECT")) {
                return false;
            }
            $xObj = $("#intStartTimeM_" + xIdx);
            if (!cfValidateSelected_jQueryObj($xObj,"開始時刻","NOSELECT")) {
                return false;
            }
            $xObj = $("#intEndTimeH_" + xIdx);
            if (!cfValidateSelected_jQueryObj($xObj,"終了時刻","NOSELECT")) {
                return false;
            }
            $xObj = $("#intEndTimeM_" + xIdx);
            if (!cfValidateSelected_jQueryObj($xObj,"終了時刻","NOSELECT")) {
                return false;
            }
            xNyuryokuFlagAll = true;
        }
    }
    <%'全て空白の場合NG'%>
    if (xNyuryokuFlagAll == false){
            alert("1つ以上の時間帯を入力してください")
            return false;
    }
    return true;

}
<%'
'************************************************************************
'*  JS関数名    : asUpdateKigyoKihonSettei
'*  機能概要    : 企業基本設定、登録更新処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asUpdateKigyoKihonSettei() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    $("img[name=imgCmdUpdate]").hide();
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apKigyoKihonParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdateKigyoKihonSettei");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asUpdateKigyoKihonSettei"
        ,url        : "../tmfk30/kensakuAjax_kigyoKihonSetteiUpdate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            $("#divMeisai").hide();
            asShowMessage(json.strResultMessage);
            $("img[name=imgCmdShowKensakuLayer]").show();
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            $("#divMeisai").hide();
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}






<%
'******
'*----- 業態店舗設定画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_GyotaiTenpoSettei
'*  機能概要    : 表示初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asInitialize_GyotaiTenpoSettei() {

    document.frmGyotaiTenpoSettei.reset();
    var xlngRecordCnt = 9
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'時間帯名称テキストボックス無効化or解除処理 '%>
        asChangeCheckSentaku(xIdx)
    }
    $("#divGyotaiTenpoSettei").show();

}
<%'
'************************************************************************
'*  JS関数名    : asChangeCheckSentaku
'*  機能概要    : 選択チェックボックスのチェック変更時処理
'*  引数        : vIdx : 行番号
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeCheckSentaku(vIdx) {
    <%'選択チェックがOFFの場合、時間帯名称テキストボックス無効化 '%>
    if ($("#lngJikantaiFlag_GyoutaiTenpo_" + vIdx).prop('checked')==true){
        $("#strJikantaiName_" + vIdx).prop("disabled", false)
    } else {
        $("#strJikantaiName_" + vIdx).prop("disabled", true)
    }
    
}
<%'
'************************************************************************
'*  JS関数名    : afValidateInput_GyotaiTenpoSettei
'*  機能概要    : 入力チェック
'*  引数        : 
'*  備考        : 業態or店舗設定画面
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afValidateInput_GyotaiTenpoSettei(){
    var xlngRecordCnt = 9
    var $xObj;
    var xNyuryokuFlag
    var xNyuryokuFlagAll = false;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {

        <%'選択チェックが有効な場合のみ入力チェック '%>
        if ($("#lngJikantaiFlag_GyoutaiTenpo_" + xIdx).prop('checked')==true) {
            <%'名称：禁則チェック・全角文字数チェック(16)・ブランクチェック '%>
            $xObj = $("#strJikantaiName_" + xIdx);
            if (!cfValidateIsBlank_jQueryObj($xObj, "生産時間帯名称")) {
                return false;
            }
            if (!cfValidateZenkakuLength_jQueryObj($xObj, 16)) {
                return false;
            }
            xNyuryokuFlagAll = true;
        }
    }
    
    <%'全て空白の場合NG'%>
    if (xNyuryokuFlagAll == false){
        alert("1つ以上の時間帯を入力してください")
        return false;
    }
    return true;

}
<%'
'************************************************************************
'*  JS関数名    : asUpdateGyotaiTenpoSettei
'*  機能概要    : 業態or店舗設定、登録更新処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asUpdateGyotaiTenpoSettei() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apGyotaiTenpoParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdateGyotaiTenpoSettei");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asUpdateGyotaiTenpoSettei"
        ,url        : "../tmfk30/kensakuAjax_gyotaiTenpoSetteiUpdate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            $("#divMeisai").hide();
            asShowMessage(json.strResultMessage);
            <% If apblnIsTenpo = True Then %>
            $("#lblTenpoSettei").text("有");
            <% End If %>
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            $("#divMeisai").hide();
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain").html(jqXHR.responseText);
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
'*  JS関数名    : asDeleteGyotaiTenpoSettei
'*  機能概要    : 業態or店舗設定、削除処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asDeleteGyotaiTenpoSettei() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apGyotaiTenpoParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asDeleteGyotaiTenpoSettei");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asDeleteGyotaiTenpoSettei"
        ,url        : "../tmfk30/kensakuAjax_gyotaiTenpoSetteiDelete.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            $("#divMeisai").hide();
            asShowMessage(json.strResultMessage);
            <% If apblnIsTenpo = True Then %>
            $("#lblTenpoSettei").text("");
            <% End If %>
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            $("#divMeisai").hide();
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}
// -->
</script>
<%
End Sub
%>
