<%
'************************************************************************
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoAllLayer_js.asp
'*  機能概要    : 調理工程表一括複写レイヤ関連のJavaScript関数（暫定版）
'*  備考        : このファイルはkensaku_js.aspにINCLUDEされる
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>


<script type="text/javascript">
<!--
<%'ParameterObj'%>
var apKensakuParameter_CopyChoriKouteihyoAllLayer;
<%'編集フラグ'%>
var apblnModified_CopyChoriKouteihyoAllLayer;
<%
    If Not apblnIsTenpo Then
%>
$(function(){
    $(document).on("change", "#frmCopyChoriKouteihyoAllLayer_Kensaku input[name='idCopyChoriKouteihyoAllLayer_lngTargetKubun']", asOnChangeTargetKubun_CopyChoriKouteihyoAllLayer);
    $(document).on("click", "#idCopyChoriKouteihyoAllLayer_blnGyotaiMenu", asOnClickGyotaiMenu_CopyChoriKouteihyoAllLayer);
    $(document).on("click", "#idCopyChoriKouteihyoAllLayer_blnTenpoMenu", asOnClickTenpoMenu_CopyChoriKouteihyoAllLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_Clear", asClear_CopyChoriKouteihyoAllLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_Search", asSearch_CopyChoriKouteihyoAllLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_SelectAll", function(){asSelectAll_CopyChoriKouteihyoAllLayer(true)});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_SelectAllCancel", function(){asSelectAll_CopyChoriKouteihyoAllLayer(false)});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_PagePrev2", function(){asReDisplay_CopyChoriKouteihyoAllLayer("imgPagePrev2")});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_PagePrev", function(){asReDisplay_CopyChoriKouteihyoAllLayer("imgPagePrev")});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_PageNext", function(){asReDisplay_CopyChoriKouteihyoAllLayer("imgPageNext")});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_PageNext2", function(){asReDisplay_CopyChoriKouteihyoAllLayer("imgPageNext2")});
    $(document).on("change", "#lngCopyChoriKouteihyoAllLayer_CurrentPage", function(){asReDisplay_CopyChoriKouteihyoAllLayer("lngCurrentPage")});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_SearchAgain", asSearchAgain_CopyChoriKouteihyoAllLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_CopyOverwrite", function(){asCopyStart_CopyChoriKouteihyoAllLayer(true);});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_CopyOnly", function(){asCopyStart_CopyChoriKouteihyoAllLayer(false);});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_Result_PagePrev2", function(){asResultReDisplay_CopyChoriKouteihyoAllLayer("imgPagePrev2")});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_Result_PagePrev", function(){asResultReDisplay_CopyChoriKouteihyoAllLayer("imgPagePrev")});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_Result_PageNext", function(){asResultReDisplay_CopyChoriKouteihyoAllLayer("imgPageNext")});
    $(document).on("click", "#imgCopyChoriKouteihyoAllLayer_Result_PageNext2", function(){asResultReDisplay_CopyChoriKouteihyoAllLayer("imgPageNext2")});
    $(document).on("change", "#lngCopyChoriKouteihyoAllLayer_Result_CurrentPage", function(){asResultReDisplay_CopyChoriKouteihyoAllLayer("lngCurrentPage")});
});
<%'
'************************************************************************
'*  JS関数名    : asOpen_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表一括複写レイヤの表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOpen_CopyChoriKouteihyoAllLayer() {
    if ($("#divMeisai").css("display") != "none" && $("#divMeisai").html().trim()) {
        <%'明細Divを非表示'%>
        $("#divMeisai").hide();
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpen_CopyChoriKouteihyoAllLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divCopyChoriKouteihyoAllLayer_Main").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divCopyChoriKouteihyoAllLayer_Main"
        ,name       : "asOpen_CopyChoriKouteihyoAllLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoAllLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidCopyChoriKouteihyoAllLayer_Result").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                $("#divCopyChoriKouteihyoAllLayer_MessageBlock").hide();
                $("#divCopyChoriKouteihyoAllLayer_Message").html("");
                $("#divCopyChoriKouteihyoAllLayer_Meisai").html("");
                apblnModified_CopyChoriKouteihyoAllLayer = false;
                asOnClickGyotaiMenu_CopyChoriKouteihyoAllLayer();
                asOnClickTenpoMenu_CopyChoriKouteihyoAllLayer();
                <%'ParameterObj取得'%>
                apKensakuParameter_CopyChoriKouteihyoAllLayer = cfCreateParameterObj("frmCopyChoriKouteihyoAllLayer_Kensaku");
                apKensakuParameter_CopyChoriKouteihyoAllLayer.addCookieDef("idCopyChoriKouteihyoAllLayer_lngDisplayCount");
                <%'クッキー値の適用 '%>
                $("#idCopyChoriKouteihyoAllLayer_lngDisplayCount").val(csLoadCookie("idCopyChoriKouteihyoAllLayer_lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                break;
            default:
                <%' エラー '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                break;
            }
            asShowLayer("divCopyChoriKouteihyoAllLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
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
'*  JS関数名    : asOnChangeTargetKubun_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表一括複写レイヤの対象変更時
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeTargetKubun_CopyChoriKouteihyoAllLayer() {
    switch($("#frmCopyChoriKouteihyoAllLayer_Kensaku input[name='idCopyChoriKouteihyoAllLayer_lngTargetKubun']:checked").val()) {
    case "<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>":
        $("#idCopyChoriKouteihyoAllLayer_TenpoSearch").hide();
        $("#idCopyChoriKouteihyoAllLayer_GyotaiSearch").show();
        $("#idCopyChoriKouteihyoAllLayer_lngGyotai > option:first").prop("selected", true);
        $("#idCopyChoriKouteihyoAllLayer_lngGyotai").change();
        break;
    case "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>":
        $("#idCopyChoriKouteihyoAllLayer_GyotaiSearch").hide();
        $("#idCopyChoriKouteihyoAllLayer_TenpoSearch").show();
        $("#idCopyChoriKouteihyoAllLayer_lngTenpo > option:first").prop("selected", true);
        $("#idCopyChoriKouteihyoAllLayer_lngTenpo").change();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnClickGyotaiMenu_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表一括複写レイヤの業態メニューチェックボックス押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnClickGyotaiMenu_CopyChoriKouteihyoAllLayer() {
    var xChecked = $("#idCopyChoriKouteihyoAllLayer_blnGyotaiMenu").prop("checked");
    $("#idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai").prop("disabled", !xChecked);
    $("#idCopyChoriKouteihyoAllLayer_GyotaiMenuGyotaiSearchArea").toggleClass("GyotaiSearchAreaOpenerSecond", xChecked);
}

<%'
'************************************************************************
'*  JS関数名    : asOnClickTenpoMenu_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表一括複写レイヤの店舗メニューチェックボックス押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnClickTenpoMenu_CopyChoriKouteihyoAllLayer() {
    var xChecked = $("#idCopyChoriKouteihyoAllLayer_blnTenpoMenu").prop("checked");
    $("#idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai").prop("disabled", !xChecked);
    $("#idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo").prop("disabled", !xChecked);
    $("#idCopyChoriKouteihyoAllLayer_TenpoMenuGyotaiSearchArea").toggleClass("GyotaiSearchAreaOpenerSecond", xChecked);
    $("#idCopyChoriKouteihyoAllLayer_TenpoMenuTenpoSearchArea").toggleClass("TenpoSearchAreaOpenerSecond", xChecked);
}

<%'
'************************************************************************
'*  JS関数名    : asClear_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表一括複写レイヤのクリアボタン押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asClear_CopyChoriKouteihyoAllLayer() {
    frmCopyChoriKouteihyoAllLayer_Kensaku.reset();
    <%'クッキー値の適用 '%>
    $("#idCopyChoriKouteihyoAllLayer_lngDisplayCount").val(csLoadCookie("idCopyChoriKouteihyoAllLayer_lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    asOnChangeTargetKubun_CopyChoriKouteihyoAllLayer();
    asOnClickGyotaiMenu_CopyChoriKouteihyoAllLayer();
    asOnClickTenpoMenu_CopyChoriKouteihyoAllLayer();
    $("#idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai > option:first").prop("selected", true);
    $("#idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai").change();
    $("#idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai > option:first").prop("selected", true);
    $("#idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai").change();
}

<%'
'************************************************************************
'*  JS関数名    : afValidateInput_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表一括複写レイヤの入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_CopyChoriKouteihyoAllLayer() {
    var xCheckedGyotaiMenu = $("#idCopyChoriKouteihyoAllLayer_blnGyotaiMenu").prop("checked");
    var xCheckedTenpoMenu = $("#idCopyChoriKouteihyoAllLayer_blnTenpoMenu").prop("checked");
    if (!xCheckedGyotaiMenu && !xCheckedTenpoMenu) {
        alert("業態メニューか店舗メニューの少なくとも一つを選択してください。");
        return false;
    }
    var $xObj;
    if (xCheckedGyotaiMenu) {
        $xObj = $("#idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai");
        if (!$xObj.val()) {
            alert("業態名を選択してください。");
            csFocus($xObj);
            return false;
        }
    }
    if (xCheckedTenpoMenu) {
        $xObj = $("#idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo");
        if (!$xObj.val()) {
            alert("店舗名を選択してください。");
            csFocus($xObj);
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asSearch_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表一括複写レイヤのメニュー検索処理(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asSearch_CopyChoriKouteihyoAllLayer() {
    if (!afValidateInput_CopyChoriKouteihyoAllLayer()) {
        return;
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'クッキー値保存 '%>
    apKensakuParameter_CopyChoriKouteihyoAllLayer.saveCookie();
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter_CopyChoriKouteihyoAllLayer.getDataMap();
    xDataMap["lngDisplayCount"] = xDataMap["idCopyChoriKouteihyoAllLayer_lngDisplayCount"];
    if (xDataMap["idCopyChoriKouteihyoAllLayer_lngTargetKubun"] == "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>") {
        xDataMap["strTargetName"] = afAjaxSearch_EscapeSJIS($("#idCopyChoriKouteihyoAllLayer_lngTenpo > option:selected").text());
    } else {
        xDataMap["strTargetName"] = afAjaxSearch_EscapeSJIS($("#idCopyChoriKouteihyoAllLayer_lngGyotai > option:selected").text());
    }
    csAspitLoad({
         selector   : "#divCopyChoriKouteihyoAllLayer_Meisai"
        ,name       : "asSearch_CopyChoriKouteihyoAllLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR){
            if ($("#hidCopyChoriKouteihyoAllLayer_MeisaiResult").val() == "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>") {
                apblnModified_CopyChoriKouteihyoAllLayer = true;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus){
            $("#frmCopyChoriKouteihyoAllLayer_Kensaku").hide();
            $("#divCopyChoriKouteihyoAllLayer_Buttons").hide();
            csSetPopupSize();
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asSelectAll_CopyChoriKouteihyoAllLayer
'*  機能概要    : 全選択変更処理（明細表示部）
'*  引数        : vCheck : true:選択、false:選択解除
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asSelectAll_CopyChoriKouteihyoAllLayer(vCheck) {
    $("#idCopyChoriKouteihyoAllLayer_MeisaiTable input.CopyChoriKouteihyoAllLayer_blnCopy:not(:disabled)").prop("checked", vCheck);
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_CopyChoriKouteihyoAllLayer
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vstrSourceId : イベント発生元オブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_CopyChoriKouteihyoAllLayer(vstrSourceId) {
    var xlngCurrentPage = 0;
    switch (vstrSourceId) {
    case "imgPagePrev2":    <%'先頭ページに戻る'%>
        xlngCurrentPage = 1;
        break;
    case "imgPagePrev":     <%'前ページに戻る'%>
        xlngCurrentPage = $("#lngCopyChoriKouteihyoAllLayer_CurrentPage").val() - 1;
        break;
    case "lngCurrentPage":  <%'指定ページへ移動'%>
        xlngCurrentPage = $("#lngCopyChoriKouteihyoAllLayer_CurrentPage").val() - 0;
        break;
    case "imgPageNext":     <%'次ページに進む'%>
        xlngCurrentPage = $("#lngCopyChoriKouteihyoAllLayer_CurrentPage").val() - 0 + 1;
        break;
    case "imgPageNext2":    <%'最終ページに進む'%>
        xlngCurrentPage = $("#hidCopyChoriKouteihyoAllLayer_hidMaxPage").val() - 0;
        break;
    }
    <%' 画面遷移ボタン部分・明細部分を非表示 '%>
    $("#divCopyChoriKouteihyoAllLayer_PageButtons").hide();
    $("#idCopyChoriKouteihyoAllLayer_MeisaiTable").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = {
         strLogName                                     : $("#strLogName").val()
        ,idCopyChoriKouteihyoAllLayer_lngTargetKubun    : $("#hidCopyChoriKouteihyoAllLayer_lngTargetKubun").val()
        ,strTargetName                                  : afAjaxSearch_EscapeSJIS($("#hidCopyChoriKouteihyoAllLayer_strTargetName").val())
        ,strWorkCreateDate                              : $("#hidCopyChoriKouteihyoAllLayer_strWorkCreateDate").val()
        ,lngDisplayCount                                : $("#hidCopyChoriKouteihyoAllLayer_lngDisplayCount").val()
        ,lngCurrentPage                                 : xlngCurrentPage
        ,strSourceId                                    : vstrSourceId
        ,idCopyChoriKouteihyoAllLayer_lngGyotai         : $("#hidCopyChoriKouteihyoAllLayer_lngGyotai").val()
        ,idCopyChoriKouteihyoAllLayer_lngTenpo          : $("#hidCopyChoriKouteihyoAllLayer_lngTenpo").val()
    };
    var xlngRecordCnt = $("#hidCopyChoriKouteihyoAllLayer_lngRecordCnt").val() - 0;
    xDataMap["lngRecordCnt"] = xlngRecordCnt;
    for (var xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
        xDataMap["lngGyotaiCode_" + xIdx] = $("#hidCopyChoriKouteihyoAllLayer_lngGyotaiCode_" + xIdx).val();
        xDataMap["lngTenpoCode_" + xIdx] = $("#hidCopyChoriKouteihyoAllLayer_lngTenpoCode_" + xIdx).val();
        var $xblnCopy = $("#idCopyChoriKouteihyoAllLayer_blnCopy_" + xIdx);
        xDataMap["blnDisabled_" + xIdx] = ($xblnCopy.prop("disabled") ? 1 : 0);
        xDataMap["blnCopy_" + xIdx] = ($xblnCopy.prop("checked") ? 1 : 0);
    }
    
    apblnModified_CopyChoriKouteihyoAllLayer = false;
    asDebugShowMap(xDataMap, "asReDisplay_CopyChoriKouteihyoAllLayer");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#idCopyChoriKouteihyoAllLayer_MeisaiMain"
        ,name       : "asReDisplay_CopyChoriKouteihyoAllLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR){
            switch ($("#hidCopyChoriKouteihyoAllLayer_MeisaiResult").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 正常にページ遷移 '%>
                apblnModified_CopyChoriKouteihyoAllLayer = true;
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                $("#divCopyChoriKouteihyoAllLayer_CopyButtons").hide();
                $("#divCopyChoriKouteihyoAllLayer_CopyFromInfo").hide();
                break;
            default:
                <%' エラー '%>
                $("#divCopyChoriKouteihyoAllLayer_CopyButtons").hide();
                $("#divCopyChoriKouteihyoAllLayer_CopyFromInfo").hide();
                $("#divCopyChoriKouteihyoAllLayer_SearchAgain").hide();
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus){
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asSearchAgain_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表の再検索ボタン押下時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asSearchAgain_CopyChoriKouteihyoAllLayer() {
    apblnModified_CopyChoriKouteihyoAllLayer = false;
    $("#divCopyChoriKouteihyoAllLayer_MessageBlock").hide();
    $("#divCopyChoriKouteihyoAllLayer_Message").html("");
    $("#divCopyChoriKouteihyoAllLayer_Meisai").html("");
    $("#frmCopyChoriKouteihyoAllLayer_Kensaku").show();
    $("#divCopyChoriKouteihyoAllLayer_Buttons").show();
}

<%'
'************************************************************************
'*  JS関数名    : asCopyStart_CopyChoriKouteihyoAllLayer
'*  機能概要    : 調理工程表の複写系ボタン押下時の処理
'*  引数        : vblnOverwrite : 上書きフラグ
'*              :    True  : 複写先に上書き複写ボタン
'*              :    False : 存在しない調理工程表のみ複写ボタン
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asCopyStart_CopyChoriKouteihyoAllLayer(vblnOverwrite) {
    var xlngRecordCnt = $("#hidCopyChoriKouteihyoAllLayer_lngRecordCnt").val() - 0;
    if ($("#hidCopyChoriKouteihyoAllLayer_blnExistCopyOutofPage").val() != "True") {
        var xNoneChecked = true;
        for (var xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
            if ($("#idCopyChoriKouteihyoAllLayer_blnCopy_" + xIdx).prop("checked")) {
                xNoneChecked = false;
            }
        }
        if (xNoneChecked) {
            alert("複写先は１つ以上選択してください。");
            return;
        }
    }
    var xConfirmMessage;
    if (vblnOverwrite) {
        xConfirmMessage = "複写元の調理工程表データを複写先に上書き複写を行います。よろしいですか？";
    } else {
        xConfirmMessage = "複写元の調理工程表データを複写先の調理工程表未作成メニューに対して複写します。よろしいですか？";
    }
    if (!confirm(xConfirmMessage)) {
        return;
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    var xDataMap = {
         strLogName         : $("#strLogName").val()
        ,lngTargetKubun     : $("#hidCopyChoriKouteihyoAllLayer_lngTargetKubun").val()
        ,strWorkCreateDate  : $("#hidCopyChoriKouteihyoAllLayer_strWorkCreateDate").val()
        ,lngDisplayCount    : $("#hidCopyChoriKouteihyoAllLayer_lngDisplayCount").val()
        ,lngGyotai          : $("#hidCopyChoriKouteihyoAllLayer_lngGyotai").val()
        ,lngTenpo           : $("#hidCopyChoriKouteihyoAllLayer_lngTenpo").val()
        ,blnOverwrite       : (vblnOverwrite ? 1 : 0)
    };
    xDataMap["lngRecordCnt"] = xlngRecordCnt;
    for (var xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
        xDataMap["lngGyotaiCode_" + xIdx] = $("#hidCopyChoriKouteihyoAllLayer_lngGyotaiCode_" + xIdx).val();
        xDataMap["lngTenpoCode_" + xIdx] = $("#hidCopyChoriKouteihyoAllLayer_lngTenpoCode_" + xIdx).val();
        var $xblnCopy = $("#idCopyChoriKouteihyoAllLayer_blnCopy_" + xIdx);
        xDataMap["blnDisabled_" + xIdx] = ($xblnCopy.prop("disabled") ? 1 : 0);
        xDataMap["blnCopy_" + xIdx] = ($xblnCopy.prop("checked") ? 1 : 0);
    }
    
    apblnModified_CopyChoriKouteihyoAllLayer = false;
    csAspitLoad({
         selector   : "#idCopyChoriKouteihyoAllLayer_MeisaiMain"
        ,name       : "asCopyStart_CopyChoriKouteihyoAllLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR){
            switch ($("#hidCopyChoriKouteihyoAllLayer_CopyResult").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                asShowMessage_CopyChoriKouteihyoAllLayer("複写登録が完了しました。<br>店舗には未公開の状態です。<br>公開設定は検索実行後の一覧画面から行ってください。");
                break;
            case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                <%' 処理対象無し '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("複写対象がありませんでした。");
                break;
            case <% cwStr(P_CON_RESULT_CODE_EXISTS_COPY_FAILED) %>:
                <%' 一部失敗 '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(P_CON_RESULT_CODE_EXISTS_COPY_FAILED) %>");
                break;
            case <% cwStr(P_CON_RESULT_CODE_ALL_COPY_FAILED) %>:
                <%' 全件失敗 '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(P_CON_RESULT_CODE_ALL_COPY_FAILED) %>");
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                break;
            default:
                <%' エラー '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus){
            $("#divCopyChoriKouteihyoAllLayer_CopyButtons").hide();
            csSetPopupSize();
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asResultReDisplay_CopyChoriKouteihyoAllLayer
'*  機能概要    : 複写結果明細再表示処理（明細表示部）
'*  引数        : vstrSourceId : イベント発生元オブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asResultReDisplay_CopyChoriKouteihyoAllLayer(vstrSourceId) {
    var xlngCurrentPage = 0;
    switch (vstrSourceId) {
    case "imgPagePrev2":    <%'先頭ページに戻る'%>
        xlngCurrentPage = 1;
        break;
    case "imgPagePrev":     <%'前ページに戻る'%>
        xlngCurrentPage = $("#lngCopyChoriKouteihyoAllLayer_Result_CurrentPage").val() - 1;
        break;
    case "lngCurrentPage":  <%'指定ページへ移動'%>
        xlngCurrentPage = $("#lngCopyChoriKouteihyoAllLayer_Result_CurrentPage").val() - 0;
        break;
    case "imgPageNext":     <%'次ページに進む'%>
        xlngCurrentPage = $("#lngCopyChoriKouteihyoAllLayer_Result_CurrentPage").val() - 0 + 1;
        break;
    case "imgPageNext2":    <%'最終ページに進む'%>
        xlngCurrentPage = $("#hidCopyChoriKouteihyoAllLayer_Result_hidMaxPage").val() - 0;
        break;
    }
    <%' 画面遷移ボタン部分・明細部分を非表示 '%>
    $("#divCopyChoriKouteihyoAllLayer_Result_PageButtons").hide();
    $("#idCopyChoriKouteihyoAllLayer_Result_MeisaiTable").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = {
         strLogName         : $("#strLogName").val()
        ,strWorkCreateDate  : $("#hidCopyChoriKouteihyoAllLayer_Result_strWorkCreateDate").val()
        ,lngDisplayCount    : $("#hidCopyChoriKouteihyoAllLayer_Result_lngDisplayCount").val()
        ,lngCurrentPage     : xlngCurrentPage
        ,strSourceId        : vstrSourceId
    };
    
    asDebugShowMap(xDataMap, "asResultReDisplay_CopyChoriKouteihyoAllLayer");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#idCopyChoriKouteihyoAllLayer_MeisaiMain"
        ,name       : "asResultReDisplay_CopyChoriKouteihyoAllLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR){
            switch ($("#hidCopyChoriKouteihyoAllLayer_CopyResult").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 正常にページ遷移 '%>
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                break;
            default:
                <%' エラー '%>
                asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_CopyChoriKouteihyoAllLayer("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus){
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_CopyChoriKouteihyoAllLayer
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asShowMessage_CopyChoriKouteihyoAllLayer(vMessage) {
    $("#divCopyChoriKouteihyoAllLayer_Message").html(vMessage);
    $("#divCopyChoriKouteihyoAllLayer_MessageBlock").show();
}

<%
    End If
%>
// -->
</script>

