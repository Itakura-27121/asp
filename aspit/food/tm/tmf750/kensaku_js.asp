<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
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
var apRegistParameter;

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
    apMeisaiParameter = cfCreateParameterObj("frmMeisai");
    apRegistParameter = cfCreateParameterObj("frmRegist");
    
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
        case "imgCmdSearch":            <%'『検索実行』（コマンド） '%>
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

        case "imgCmdInsert":            <%'『新規登録』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'レイヤ表示 '%>
            asOpenPopupInsertLayer();
            break;

        case "imgBtnSearchLayer":       <%'『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;

        case "imgReset":                <%'『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;

        case "imgInsert_Regist":        <%'『登録』（廃棄理由設定レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_RegistLayer()) {
                break;
            }
            if (!confirm(MSG_COMF002)) {
                break;
            }
            
            <%'登録実行 '%>
            asInsert_RegistLayer();
            break;

        case "imgUpdate_Regist":        <%'『更新』（廃棄理由設定レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_RegistLayer()) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            
            <%'更新実行 '%>
            asUpdate_RegistLayer();
            break;

        case "imgDelete_Regist":        <%'『削除』（廃棄理由設定レイヤ・ボタン） '%>

            if (!confirm(MSG_COMF004)) {
                break;
            }
            
            <%'削除実行 '%>
            asDelete_RegistLayer();
            break;

        case "imgCopy_Regist":          <%'『複写』（廃棄理由設定レイヤ・ボタン） '%>
            asOpenPopupCopyLayer()
            break;

        case "imgReset_Regist":         <%'『入力リセット』（廃棄理由設定レイヤ・ボタン） '%>
            //if (confirm(MSG_COMF016)) {
                asInitialize_Regist(true);
            //}
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $("#idHaikiRiyuuCodeMethod input[name=lngHaikiRiyuuCodeMethod]").click(asChangeHaikiRiyuuCodeMethod);
    
    <%'表示初期化処理 '%>
    <% If apblnMasterExistFlag = True Then%>
        asInitialize(false);
    <% Else%>
        asInitialize_InsertLayer();
    <% End If%>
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
'*  備考        : マスタデータ有りの場合（明細画面表示）
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
        asToggleDivKensaku(true);
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    <%'表示制御 '%>
    asChangeHaikiRiyuuCodeMethod();
    if (!vResetFlg) {
        asToggleDivKensaku(false);
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}
<%'
'************************************************************************
'*  JS関数名    : asInitialize_InsertLayer
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : マスタデータ無しの場合（登録画面表示）
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asInitialize_InsertLayer() {

    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    <%'表示制御 '%>
    asChangeHaikiRiyuuCodeMethod();
    asToggleDivKensaku(false);
    <%'コマンドボタンの表示制御 '%>
    $("img[name=imgCmdSearch]").show();
    $("img[name=imgCmdInsert]").show();
        
    <%'コマンド部の横幅調整 '%>
    csSetCommandWidth();
    
    <%'廃棄理由設定レイヤ表示（新規登録モード） '%>
    asChangeHaikiRiyuuKubun()
    $("img[name=imgInsert_Regist]").show();
    $("img[name=imgUpdate_Regist]").hide();
    $("img[name=imgDelete_Regist]").hide();
    $("img[name=imgCopy_Regist]").hide();
    $("#lngHaikiKubun_Regist").show();
    $("#lblHaikiKubun_Regist").hide();
    $("#idMessageBlock_Regist").hide();
    $("#divMain_Regist").show();
    asShowLayer("divRegistLayer");
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function afValidateInput(){
    
    <%'コード：コードチェック・半角文字数チェック(2)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idHaikiRiyuuCodeMethod input[name=lngHaikiRiyuuCodeMethod]:checked").val();

    $xObj = $("#strHaikiRiyuuCodeFrom");
    $xObj2 = $("#strHaikiRiyuuCodeTo");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsCode_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 2)) {
        return false;
    }
    if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
        cfValidateSQL_jQueryObj($xObj2);
        if (!cfValidateIsCode_jQueryObj($xObj2)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj2, 2)) {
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
    <%'名称：禁則チェック・全角文字数チェック(30) '%>
    $xObj = $("#strHaikiRiyuuName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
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
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
'*  JS関数名    : asChangeHaikiRiyuuCodeMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asChangeHaikiRiyuuCodeMethod() {
    var xHaikiRiyuuCodeMethod = $("#idHaikiRiyuuCodeMethod input[name=lngHaikiRiyuuCodeMethod]:checked").val();
    switch (xHaikiRiyuuCodeMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        //値指定
        $("#strHaikiRiyuuCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strHaikiRiyuuCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strHaikiRiyuuCode").prop("disabled", true).addClass("txtDisabled");
        $("#idHaikiRiyuuCodeTextArea").hide();
        $("#idHaikiRiyuuCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strHaikiRiyuuCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strHaikiRiyuuCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strHaikiRiyuuCode").prop("disabled", true).addClass("txtDisabled");
        $("#idHaikiRiyuuCodeTextArea").hide();
        $("#idHaikiRiyuuCodeText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
        ,url        : "../tmf750/kensakuLoad_meisai.asp"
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
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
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
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"]         = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"]          = xDataMap["hidCurrentPage"];
    xDataMap["lngHaikiKubun"]           = $("#hidlngHaikiKubun").val();
    xDataMap["strHaikiRiyuuCodeFrom"]   = $("#hidstrHaikiRiyuuCodeFrom").val();
    xDataMap["strHaikiRiyuuCodeTo"]     = $("#hidstrHaikiRiyuuCodeTo").val();
    xDataMap["lngHaikiRiyuuCodeMethod"] = $("#hidlngHaikiRiyuuCodeMethod").val();
    xDataMap["strHaikiRiyuuName"]       = afAjaxSearch_EscapeSJIS($("#hidstrHaikiRiyuuName").val());
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tmf750/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 廃棄理由設定レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : ※新規登録
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asOpenPopupInsertLayer() {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_Regist").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = $("#lngMeisaiDisplayCount").val();
    xDataMap["lngCurrentPage"]  = $("#hidCurrentPage").val();
    xDataMap["lngRegistMode"]   = <% cwStr(P_CON_REGIST_MODE_INSERT) %>
    asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMeisai_Regist").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Regist"
        ,name       : "asOpenPopupInsertLayer"
        ,url        : "../tmf750/kensakuLoad_RegistLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOpenPopupInsertLayer_success
        ,error      : asOpenPopupInsertLayer_error
        ,complete   : asOpenPopupInsertLayer_complete
    });
}
function asOpenPopupInsertLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidRegistLayerResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            asChangeHaikiRiyuuKubun();
            asChangeInputOrLabel(true);
            $("img[name=imgInsert_Regist]").show();
            $("img[name=imgUpdate_Regist]").hide();
            $("img[name=imgDelete_Regist]").hide();
            $("img[name=imgCopy_Regist]").hide();
            $("#idMessageBlock_Regist").hide();
            $("#divMain_Regist").show();
            <%'閉じる前の確認要求(共通関数を上書き) '%>
            asCreateConfirmClosePopup();
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Regist("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Regist("<% Response.Write MSG_ERR057 %>");
            break;
    }
    asShowLayer("divRegistLayer");
}
function asOpenPopupInsertLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Regist("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(jqXHR.responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOpenPopupInsertLayer_complete(responseText, textStatus, jqXHR) {
    <%'ajaxWait画面非表示化'%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asCreateConfirmClosePopup
'*  機能概要    : 閉じる前の確認要求(共通関数を上書き)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asCreateConfirmClosePopup() {
        
    cfConfirmClosePopup = function() {
        var xFlgModify = false;
        if ($("input[name=lngHaikiKubun_Regist]:checked").val() !== cfConfirmClosePopup.lngHaikiKubun_Regist) {
            xFlgModify = true;
        }
        if ($("#strHaikiRiyuuCode_Regist").val() !== cfConfirmClosePopup.strHaikiRiyuuCode_Regist) {
            xFlgModify = true;
        }
        if ($("#strHaikiRiyuuName_Regist").val() !== cfConfirmClosePopup.strHaikiRiyuuName_Regist) {
            xFlgModify = true;
        }
        if ($("#lngSyokihyojiFlag_Regist").prop("checked") !== cfConfirmClosePopup.lngSyokihyojiFlag_Regist) {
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
    cfConfirmClosePopup.lngHaikiKubun_Regist = $("input[name=lngHaikiKubun_Regist]:checked").val();
    cfConfirmClosePopup.strHaikiRiyuuCode_Regist = $("#strHaikiRiyuuCode_Regist").val();
    cfConfirmClosePopup.strHaikiRiyuuName_Regist = $("#strHaikiRiyuuName_Regist").val();
    cfConfirmClosePopup.lngSyokihyojiFlag_Regist = $("#lngSyokihyojiFlag_Regist").prop("checked");
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUpdateLayer
'*  機能概要    : 廃棄理由設定レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : ※更新・削除
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asOpenPopupUpdateLayer(vHaikiRiyuuKubun, vHaikiRiyuuCode) {
    <%'レイヤ明細Divを非表示'%>
    $("#divMain_Regist").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = $("#lngMeisaiDisplayCount").val();
    xDataMap["lngCurrentPage"]  = $("#hidCurrentPage").val();
    xDataMap["lngHaikiKubun_Regist"]  = vHaikiRiyuuKubun;
    xDataMap["strHaikiRiyuuCode_Regist"]  = vHaikiRiyuuCode;
    xDataMap["lngRegistMode"]   = <% cwStr(P_CON_REGIST_MODE_UPDATE) %>
    asDebugShowMap(xDataMap, "asOpenPopupUpdateLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divMeisai_Regist").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Regist"
        ,name       : "asOpenPopupUpdateLayer"
        ,url        : "../tmf750/kensakuLoad_RegistLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOpenPopupUpdateLayer_success
        ,error      : asOpenPopupUpdateLayer_error
        ,complete   : asOpenPopupUpdateLayer_complete
    });
}
function asOpenPopupUpdateLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidRegistLayerResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            asChangeHaikiRiyuuKubun();
            asChangeInputOrLabel(false);
            $("img[name=imgInsert_Regist]").hide();
            $("img[name=imgUpdate_Regist]").show();
            $("img[name=imgDelete_Regist]").show();
            $("img[name=imgCopy_Regist]").show();
            $("#idMessageBlock_Regist").hide();
            $("#divMain_Regist").show();
            <%'閉じる前の確認要求(共通関数を上書き) '%>
            asCreateConfirmClosePopup();
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' 他ユーザーによる削除 '%>
            asShowMessage_Regist($("#hidRegistLayerResultMessage").val());
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Regist("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Regist("<% Response.Write MSG_ERR057 %>");
            break;
    }
    asShowLayer("divRegistLayer");
}
function asOpenPopupUpdateLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Regist("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(jqXHR.responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOpenPopupUpdateLayer_complete(responseText, textStatus, jqXHR) {
    <%'ajaxWait画面非表示化'%>
    afAjaxWaitHide();
}



<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Regist
'*  機能概要    : 指定メッセージを表示する（廃棄理由設定レイヤ）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asShowMessage_Regist(vMessage) {
    $("#spanMessage_Regist").html(vMessage);
    $("#idMessageBlock_Regist").show();
    $("#divMain_Regist").hide();
    cfConfirmClosePopup = function() {return true};
    afAjaxWaitHide();
}








<%
'******
'*----- 廃棄理由設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asChangeHaikiRiyuuKubun
'*  機能概要    : 廃棄理由区分切り替え時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asChangeHaikiRiyuuKubun() {

    var xKubun = $("#lngHaikiKubun_Regist input[name=lngHaikiKubun_Regist]:checked").val()

    if (xKubun == "<% cwStr(P_CON_HAIKIKUBUN_MENU) %>"){
        $("#idSyokiHyojiSettei_<% cwStr(P_CON_HAIKIKUBUN_MENU) %>").css("display","block");
        $("#idSyokiHyojiSettei_<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>").css("display","none");
    } else {
        $("#idSyokiHyojiSettei_<% cwStr(P_CON_HAIKIKUBUN_MENU) %>").css("display","none");
        $("#idSyokiHyojiSettei_<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>").css("display","block");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeInputOrLabel
'*  機能概要    : 廃棄区分、廃棄理由コードの表示切り替え
'*  引数        : vblnInput ： true 入力項目表示 / false ラベル表示
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asChangeInputOrLabel(vblnInput) {

    if (vblnInput){
        $("#lngHaikiKubun_Regist").show();
        $("#strHaikiRiyuuCode_Regist").show();
        $("img[name=imgRequired_HaikiRiyuuCode_Regist]").show();
        $("#lblHaikiKubun_Regist").hide();
        $("#lblHaikiRiyuuCode_Regist").hide();
    } else {
        $("#lngHaikiKubun_Regist").hide();
        $("#strHaikiRiyuuCode_Regist").hide();
        $("img[name=imgRequired_HaikiRiyuuCode_Regist]").hide();
        $("#lblHaikiKubun_Regist").show();
        $("#lblHaikiRiyuuCode_Regist").show();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Regist
'*  機能概要    : 廃棄理由設定レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asInitialize_Regist(vResetFlg) {

    var xRegistMode = $("#lngRegistMode").val();
    document.frmRegist.reset();
    <%' 処理モードは変更しない '%>
    $("#lngRegistMode").val(xRegistMode);
    asChangeHaikiRiyuuKubun();
    if (xRegistMode == <% cwStr(P_CON_REGIST_MODE_COPY) %>){
        $("#lngSyokihyojiFlag_Regist").prop("checked",false);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupCopyLayer
'*  機能概要    : 廃棄理由設定レイヤ表示
'*  引数        : 無し
'*  備考        : ※複写モードに切り替え
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asOpenPopupCopyLayer() {
    
    asChangeInputOrLabel(true);
    $("img[name=imgInsert_Regist]").show();
    $("img[name=imgUpdate_Regist]").hide();
    $("img[name=imgDelete_Regist]").hide();
    $("img[name=imgCopy_Regist]").hide();
    $("#lngSyokihyojiFlag_Regist").prop("checked",false);
    $("#lngRegistMode").val(<% cwStr(P_CON_REGIST_MODE_COPY) %>);
    
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_RegistLayer
'*  機能概要    : 入力検索条件を検証する(廃棄理由設定レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function afValidateInput_RegistLayer() {
    var $xObj;
    var xRegistMode = $("#lngRegistMode").val();
    switch (xRegistMode){
        case "<% cwStr(P_CON_REGIST_MODE_INSERT) %>":
        case "<% cwStr(P_CON_REGIST_MODE_COPY) %>":
        <%'コード：必須チェック・コードチェック・半角文字数チェック(2) '%>
        $xObj = $("#strHaikiRiyuuCode_Regist");
        if (!cfValidateIsBlank_jQueryObj($xObj, "廃棄理由コード")) {
            return false;
        }
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 2)) {
            return false;
        }       
    }

    <%'名称：禁則チェック・必須チェック・全角文字数チェック(30) '%>
    $xObj = $("#strHaikiRiyuuName_Regist");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "廃棄理由名称")) {
        return false;
    }
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_RegistLayer
'*  機能概要    : 登録処理（廃棄理由設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asInsert_RegistLayer() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apRegistParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asInsert_RegistLayer");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asInsert_RegistLayer"
        ,url        : "../tmf750/kensakuAjax_insert.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_DUPLICATE) %>) {
                asShowMessageAndMain_Regist(json.strResultMessage);
            }else{
                asShowMessage_Regist(json.strResultMessage);
            }
            <%'明細再表示処理 '%>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                asReDisplay_MeisaiSearch_AfterRegist(json)
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Regist("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Regist").html(jqXHR.responseText);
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
'*  JS関数名    : asShowMessageAndMain_Regist
'*  機能概要    : 入力画面を残したまま指定メッセージを表示する（廃棄理由設定レイヤ）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asShowMessageAndMain_Regist(vMessage) {
    $("#spanMessage_Regist").html(vMessage);
    $("#idMessageBlock_Regist").show();
    $("#divMain_Regist").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_RegistLayer
'*  機能概要    : 更新処理（廃棄理由設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asUpdate_RegistLayer() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apRegistParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_RegistLayer");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asUpdate_RegistLayer"
        ,url        : "../tmf750/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage_Regist(json.strResultMessage);
            <%'明細再表示処理 '%>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                asReDisplay_MeisaiSearch_AfterRegist(json)
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Regist("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Regist").html(jqXHR.responseText);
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
'*  JS関数名    : asDelete_RegistLayer
'*  機能概要    : 削除処理（廃棄理由設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asDelete_RegistLayer() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apRegistParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asDelete_RegistLayer");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asDelete_RegistLayer"
        ,url        : "../tmf750/kensakuAjax_delete.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage_Regist(json.strResultMessage);
            <%'明細再表示処理 '%>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                asReDisplay_MeisaiSearch_AfterRegist(json)
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Regist("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Regist").html(jqXHR.responseText);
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
'*  JS関数名    : asReDisplay_MeisaiSearch_AfterRegist
'*  機能概要    : 明細再表示処理（登録・更新・削除後）
'*  引数        : json ：処理結果JSON
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
function asReDisplay_MeisaiSearch_AfterRegist(json) {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngHaikiKubun"]             = json.lngHaikiKubun_RegistLayer;
    xDataMap["strHaikiRiyuuCodeFrom"]     = json.strHaikiRiyuuCodeFrom_RegistLayer;
    xDataMap["strHaikiRiyuuCodeTo"]       = json.strHaikiRiyuuCodeTo_RegistLayer;
    xDataMap["lngHaikiRiyuuCodeMethod"]   = json.lngHaikiRiyuuCodeMethod_RegistLayer;
    xDataMap["strHaikiRiyuuName"]         = afAjaxSearch_EscapeSJIS(json.strHaikiRiyuuName_RegistLayer);
    xDataMap["lngDisplayCount"]           = json.lngDisplayCount_RegistLayer;
    xDataMap["lngCurrentPage"]            = json.lngCurrentPage_RegistLayer;
    xDataMap["lngRcdNumber"]              = (json.lngDisplayCount_RegistLayer - 0) * (json.lngCurrentPage_RegistLayer - 2);
    xDataMap["lngPageHoukou"]             = 1;

    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch_AfterRegist");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch_AfterRegist"
        ,url        : "../tmf750/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

// -->
</script>
<%
End Sub
%>
