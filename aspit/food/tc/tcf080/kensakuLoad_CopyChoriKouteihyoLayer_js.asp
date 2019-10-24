<%
'************************************************************************
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoLayer_js.asp
'*  機能概要    : 調理工程表の複写レイヤ関連のJavaScript関数（暫定版）
'*  備考        : このファイルはkensaku_js.aspにINCLUDEされる
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>


<script type="text/javascript">
<!--
<%'ParameterObj'%>
var apKensakuParameter_CopyChoriKouteihyoLayer;
<%'DateObj'%>
var apBaseDate_CopyChoriKouteihyoLayer;
<%'編集フラグ'%>
var apblnModified_CopyChoriKouteihyoLayer;
<%
    If Not apblnIsTenpo Then
%>
$(function(){
    $(document).on("click", "#idCopyChoriKouteihyoLayer_ToggleCriteria", asToggleCriteria_CopyChoriKouteihyoLayer);
    $(document).on("change", "#frmCopyChoriKouteihyoLayer_Kensaku input[name='idCopyChoriKouteihyoLayer_lngChouriKouteiKubun']", asOnChangeChouriKouteiKubun_CopyChoriKouteihyoLayer);
    $(document).on("change", "#frmCopyChoriKouteihyoLayer_Kensaku input[name='idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod']", asOnChangeMenuCodeShiteiMethod_CopyChoriKouteihyoLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoLayer_Clear", asClear_CopyChoriKouteihyoLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoLayer_Search", asSearch_CopyChoriKouteihyoLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoLayer_PagePrev2, #imgCopyChoriKouteihyoLayer_PagePrev", asReDisplay_CopyChoriKouteihyoLayer);
    $(document).on("click", "#imgCopyChoriKouteihyoLayer_PageNext, #imgCopyChoriKouteihyoLayer_PageNext2", asReDisplay_CopyChoriKouteihyoLayer);
    $(document).on("change", "#lngCopyChoriKouteihyoLayer_CurrentPage", asReDisplay_CopyChoriKouteihyoLayer);
    $(document).on("click", "#tblCopyChoriKouteihyoLayer_Meisai img.btnChoose", asChooseMenu_CopyChoriKouteihyoLayer);
});


<%'
'************************************************************************
'*  JS関数名    : asOpen_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤの表示(ajax)
'*  引数        : vParameterMap : 以下の要素を持つオブジェクト
'*              :   {strChouriKouteihyoId : 調理工程表ID
'*              :   ,lngChouriKouteiKubun : 調理工程区分(2:業態メニュー、3:店舗メニュー)
'*              :   ,lngTenpoGyotaiCd     : 店舗業態CD
'*              :   ,strTenpoGyotaiName   : 店舗業態名称
'*              :   ,lngNewOldKubun       : 新旧区分(0:現、2:新)
'*              :   ,strMenuCd            : メニューCD
'*              :   ,strMenuName          : メニュー名称
'*              :   }
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOpen_CopyChoriKouteihyoLayer(vParameterMap) {
    if (!vParameterMap
     || !vParameterMap.strChouriKouteihyoId
     || (vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_GYOTAI) %> && vParameterMap.lngChouriKouteiKubun != <% cwStr(P_CON_CHOURI_KBN_TENPO) %>)
     || !vParameterMap.lngTenpoGyotaiCd
     || !vParameterMap.strTenpoGyotaiName
     || (vParameterMap.lngNewOldKubun != <% cwStr(P_CON_NEWOLD_KBN_OLD) %> && vParameterMap.lngNewOldKubun != <% cwStr(P_CON_NEWOLD_KBN_NEW) %>)
     || !vParameterMap.strMenuCd
     || !vParameterMap.strMenuName) {
        alert("情報の取得に失敗しました。調理工程表一覧画面から検索しなおしてください。");
        return;
    }
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = vParameterMap;
    xDataMap["strLogName"]         = $("#strLogName").val();
    xDataMap["strTenpoGyotaiName"] = afAjaxSearch_EscapeSJIS(xDataMap["strTenpoGyotaiName"]);
    xDataMap["strMenuName"]        = afAjaxSearch_EscapeSJIS(xDataMap["strMenuName"]);
    xDataMap["strLayoutName"]      = afAjaxSearch_EscapeSJIS(xDataMap["strLayoutName"]);
    <%' レイヤ明細Divをクリア '%>
    $("#divCopyChoriKouteihyoLayer_Main").html("");
    $("#divCopyChoriKouteihyoLayer_MessageBlock").hide();
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divCopyChoriKouteihyoLayer_Main"
        ,name       : "asOpen_CopyChoriKouteihyoLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidCopyChoriKouteihyoLayer_Result").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                apblnModified_CopyChoriKouteihyoLayer = false;
                <%'ParameterObj取得'%>
                apKensakuParameter_CopyChoriKouteihyoLayer = cfCreateParameterObj("frmCopyChoriKouteihyoLayer_Kensaku");
                apKensakuParameter_CopyChoriKouteihyoLayer.addCookieDef("idCopyChoriKouteihyoLayer_lngDisplayCount");
                <%'クッキー値の適用 '%>
                $("#idCopyChoriKouteihyoLayer_lngDisplayCount").val(csLoadCookie("idCopyChoriKouteihyoLayer_lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
                <%'DateObj取得'%>
                apBaseDate_CopyChoriKouteihyoLayer = cfCreateDateObj("idCopyChoriKouteihyoLayer_dateBaseDate", "基準日");
                apBaseDate_CopyChoriKouteihyoLayer.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
                apBaseDate_CopyChoriKouteihyoLayer.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
                <%'カレンダーの設定'%>
                $(document).on("change", "#idCopyChoriKouteihyoLayer_dateBaseDate select", apBaseDate_CopyChoriKouteihyoLayer.setWeekName);
                $(document).on("click", "#imgCopyChoriKouteihyoLayer_dateBaseDate_Calender", apBaseDate_CopyChoriKouteihyoLayer.showCalendar);
                apBaseDate_CopyChoriKouteihyoLayer.setWeekName();
                break;
            case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                <%' レイアウト情報取得失敗'%>
                $("#divCopyChoriKouteihyoLayer_Message").html("情報の取得に失敗しました。調理工程表一覧画面から検索しなおしてください。");
                $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                $("#divCopyChoriKouteihyoLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
                break;
            default:
                <%' エラー '%>
                $("#divCopyChoriKouteihyoLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
                break;
            }
            asShowLayer("divCopyChoriKouteihyoLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            $("#divCopyChoriKouteihyoLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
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
'*  JS関数名    : asToggleCriteria_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤの検索条件部の表示切替
'*  引数        : vFlg：true:表示する、false:非表示にする、その他:切替
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asToggleCriteria_CopyChoriKouteihyoLayer(vFlg) {
    var xFlg;
    if (typeof vFlg == "boolean") {
        xFlg = vFlg;
    } else {
        xFlg = ($("#imgCopyChoriKouteihyoLayer_ToggleCriteria").attr("title") !== "閉じる");
    }
    $("#tableCopyChoriKouteihyoLayer_ToggleCriteria").toggle(xFlg);
    <%'画像を変更 '%>
    $("#imgCopyChoriKouteihyoLayer_ToggleCriteria").attr("title",(xFlg ? "閉じる" : "開く"))
                                                   .attr("alt",  (xFlg ? "閉じる" : "開く"))
                                                   .attr("src",  (xFlg ? "<% cwStr(G_CON_IMG_ICON_TREE_OPEN) %>" : "<% cwStr(G_CON_IMG_ICON_TREE_CLOSE) %>"));
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeChouriKouteiKubun_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤの対象変更時
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeChouriKouteiKubun_CopyChoriKouteihyoLayer() {
    switch($("#frmCopyChoriKouteihyoLayer_Kensaku input[name='idCopyChoriKouteihyoLayer_lngChouriKouteiKubun']:checked").val()) {
    case "<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>":
        $("#idCopyChoriKouteihyoLayer_TenpoSearch").hide();
        $("#idCopyChoriKouteihyoLayer_lngTenpoMenuGroup").hide();
        $("#idCopyChoriKouteihyoLayer_lngTenpoMenuBumon").hide();
        $("#idCopyChoriKouteihyoLayer_GyotaiSearch").show();
        $("#idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup").show();
        $("#idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon").show();
        $("#idCopyChoriKouteihyoLayer_lngGyotai > option:first").prop("selected", true);
        $("#idCopyChoriKouteihyoLayer_lngGyotai").change();
        break;
    case "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>":
        $("#idCopyChoriKouteihyoLayer_GyotaiSearch").hide();
        $("#idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup").hide();
        $("#idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon").hide();
        $("#idCopyChoriKouteihyoLayer_TenpoSearch").show();
        $("#idCopyChoriKouteihyoLayer_lngTenpoMenuGroup").show();
        $("#idCopyChoriKouteihyoLayer_lngTenpoMenuBumon").show();
        $("#idCopyChoriKouteihyoLayer_lngTenpo > option:first").prop("selected", true);
        $("#idCopyChoriKouteihyoLayer_lngTenpo").change();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeMenuCodeShiteiMethod_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤのメニューコード指定変更時
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeMenuCodeShiteiMethod_CopyChoriKouteihyoLayer() {
    switch($("#frmCopyChoriKouteihyoLayer_Kensaku input[name='idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod']:checked").val()) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#idCopyChoriKouteihyoLayer_strMenuCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_strMenuCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_strMenuCode").prop("disabled", true).addClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_MenuCodeTextArea").hide();
        $("#idCopyChoriKouteihyoLayer_MenuCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#idCopyChoriKouteihyoLayer_strMenuCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_strMenuCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_strMenuCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_MenuCodeText").hide();
        $("#idCopyChoriKouteihyoLayer_MenuCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#idCopyChoriKouteihyoLayer_strMenuCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_strMenuCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_strMenuCode").prop("disabled", true).addClass("txtDisabled");
        $("#idCopyChoriKouteihyoLayer_MenuCodeTextArea").hide();
        $("#idCopyChoriKouteihyoLayer_MenuCodeText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asClear_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤのクリアボタン押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asClear_CopyChoriKouteihyoLayer() {
    frmCopyChoriKouteihyoLayer_Kensaku.reset();
    asOnChangeChouriKouteiKubun_CopyChoriKouteihyoLayer();
}

<%'
'************************************************************************
'*  JS関数名    : afValidateInput_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤの入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_CopyChoriKouteihyoLayer() {
    
    <%'メニューコード：食材コードチェック・半角文字数チェック(14)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idCopyChoriKouteihyoLayer_MenuCodeShiteiMethod input[name=idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#idCopyChoriKouteihyoLayer_strMenuCodeFrom");
        $xObj2 = $("#idCopyChoriKouteihyoLayer_strMenuCodeTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 14)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 14)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() > $xObj2.val()) {
                    alert("コードの範囲指定が誤っています。");
                    csFocus($xObj);
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        $xObj = $("#idCopyChoriKouteihyoLayer_strMenuCode");
        $xObj2 = $("#idCopyChoriKouteihyoLayer_strMenuCodeTemp");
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
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                    csFocus($xObj);
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 14)) {
                    csFocus($xObj);
                    return false;
                }
            } else {
                xArray.splice(xIdx, 1);
            }
        }
        if (xArray.length > <% cwStr(P_CON_MAX_CODE_MULTIPLE) %>) {
            alert("<% cwStr(P_CON_MAX_CODE_MULTIPLE) %>件まで指定可能です。");
            csFocus($xObj);
            return false;
        }
        $xObj.val(xArray.join("\n"));
        break;
    }
    <%'メニュー名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idCopyChoriKouteihyoLayer_strMenuName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    <%'基準日：日付妥当性チェック '%>
    var $xFromY = $("#idCopyChoriKouteihyoLayer_dateBaseDate_Y");
    var $xFromM = $("#idCopyChoriKouteihyoLayer_dateBaseDate_M");
    var $xFromD = $("#idCopyChoriKouteihyoLayer_dateBaseDate_D");
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    if (!$("#idCopyChoriKouteihyoLayer_blnMenuCurrent").prop("checked")
     && !$("#idCopyChoriKouteihyoLayer_blnMenuBefore").prop("checked")
     && !$("#idCopyChoriKouteihyoLayer_blnMenuEnded").prop("checked")) {
        alert("基準日時点の取扱いを１つ以上選択してください。");
        csFocus($("#idCopyChoriKouteihyoLayer_blnMenuCurrent"));
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asSearch_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤのメニュー検索処理(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asSearch_CopyChoriKouteihyoLayer() {
    if (!afValidateInput_CopyChoriKouteihyoLayer()) {
        return;
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    $("#divCopyChoriKouteihyoLayer_MessageBlock").hide();
    apblnModified_CopyChoriKouteihyoLayer = false;
    <%'クッキー値保存 '%>
    apKensakuParameter_CopyChoriKouteihyoLayer.saveCookie();
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter_CopyChoriKouteihyoLayer.getDataMap();
    xDataMap["strChouriKouteihyoId"] = $("#hidCopyChoriKouteihyoLayer_CopyKouteihyoId").val();
    if (xDataMap["idCopyChoriKouteihyoLayer_lngChouriKouteiKubun"] == "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>") {
        xDataMap["strTargetName"] = afAjaxSearch_EscapeSJIS($("#idCopyChoriKouteihyoLayer_lngTenpo > option:selected").text());
    } else {
        xDataMap["strTargetName"] = afAjaxSearch_EscapeSJIS($("#idCopyChoriKouteihyoLayer_lngGyotai > option:selected").text());
    }
    csAspitLoad({
         selector   : "#divCopyChoriKouteihyoLayer_Meisai"
        ,name       : "asSearch_CopyChoriKouteihyoLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoLayerLoad_SearchMenu.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR){
            if ($("#hidCopyChoriKouteihyoLayer_MeisaiResult").val() == "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>") {
                apblnModified_CopyChoriKouteihyoLayer = true;
                asToggleCriteria_CopyChoriKouteihyoLayer(false);
            }
        }
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asToggleCriteria_CopyChoriKouteihyoLayer(false);
            $("#divCopyChoriKouteihyoLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
        }
        ,complete   : function(jqXHR, textStatus){
            csSetPopupSize();
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤのページ遷移処理(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_CopyChoriKouteihyoLayer() {
    var xlngDisplayCount = $("#hidCopyChoriKouteihyoLayer_lngDisplayCount").val() - 0;
    var xlngPageHoukou;
    var xlngRcdNumber = $("#hidCopyChoriKouteihyoLayer_lngRcdNumber").val() - 0;
    switch (this.id) {
    case "imgCopyChoriKouteihyoLayer_PagePrev2":   <%'先頭ページに戻る'%>
        xlngPageHoukou = 2;
        xlngRcdNumber = xlngDisplayCount;
        break;
    case "imgCopyChoriKouteihyoLayer_PagePrev":    <%'前ページに戻る'%>
        xlngPageHoukou = 2;
        break;
    case "lngCopyChoriKouteihyoLayer_CurrentPage":  <%'指定ページへ移動'%>
        xlngPageHoukou = 2;
        xlngRcdNumber = (xlngDisplayCount * ($("#lngCopyChoriKouteihyoLayer_CurrentPage").val() - 0));
        break;
    case "imgCopyChoriKouteihyoLayer_PageNext":    <%'次ページに進む'%>
        xlngPageHoukou = 1;
        break;
    case "imgCopyChoriKouteihyoLayer_PageNext2":   <%'最終ページに進む'%>
        xlngPageHoukou = 2;
        xlngRcdNumber = (xlngDisplayCount * ($("#hidCopyChoriKouteihyoLayer_MaxPage").val() - 0));
        break;
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = {
         strLogName                                         : $("#strLogName").val()
        ,strChouriKouteihyoId                               : $("#hidCopyChoriKouteihyoLayer_CopyKouteihyoId").val()
        ,strTargetName                                      : afAjaxSearch_EscapeSJIS($("#hidCopyChoriKouteihyoLayer_strTargetName").val())
        ,idCopyChoriKouteihyoLayer_lngChouriKouteiKubun     : $("#hidCopyChoriKouteihyoLayer_lngChouriKouteiKubun").val()
        ,idCopyChoriKouteihyoLayer_lngPageHoukou            : xlngPageHoukou
        ,idCopyChoriKouteihyoLayer_lngDisplayCount          : xlngDisplayCount
        ,idCopyChoriKouteihyoLayer_lngRcdNumber             : xlngRcdNumber
        ,idCopyChoriKouteihyoLayer_lngGyotai                : $("#hidCopyChoriKouteihyoLayer_lngGyotai").val()
        ,idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup       : $("#hidCopyChoriKouteihyoLayer_lngGyotaiMenuGroup").val()
        ,idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon       : $("#hidCopyChoriKouteihyoLayer_lngGyotaiMenuBumon").val()
        ,idCopyChoriKouteihyoLayer_lngTenpo                 : $("#hidCopyChoriKouteihyoLayer_lngTenpo").val()
        ,idCopyChoriKouteihyoLayer_lngTenpoMenuGroup        : $("#hidCopyChoriKouteihyoLayer_lngTenpoMenuGroup").val()
        ,idCopyChoriKouteihyoLayer_lngTenpoMenuBumon        : $("#hidCopyChoriKouteihyoLayer_lngTenpoMenuBumon").val()
        ,idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod  : $("#hidCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod").val()
        ,idCopyChoriKouteihyoLayer_strMenuCodeFrom          : $("#hidCopyChoriKouteihyoLayer_strMenuCodeFrom").val()
        ,idCopyChoriKouteihyoLayer_strMenuCodeTo            : $("#hidCopyChoriKouteihyoLayer_strMenuCodeTo").val()
        ,idCopyChoriKouteihyoLayer_strMenuCode              : $("#hidCopyChoriKouteihyoLayer_strMenuCode").val()
        ,idCopyChoriKouteihyoLayer_strMenuName              : afAjaxSearch_EscapeSJIS($("#hidCopyChoriKouteihyoLayer_strMenuName").val())
        ,idCopyChoriKouteihyoLayer_dateBaseDate             : $("#hidCopyChoriKouteihyoLayer_dateBaseDate").val()
        ,idCopyChoriKouteihyoLayer_blnMenuBefore            : $("#hidCopyChoriKouteihyoLayer_blnMenuBefore").val()
        ,idCopyChoriKouteihyoLayer_blnMenuCurrent           : $("#hidCopyChoriKouteihyoLayer_blnMenuCurrent").val()
        ,idCopyChoriKouteihyoLayer_blnMenuEnded             : $("#hidCopyChoriKouteihyoLayer_blnMenuEnded").val()
    };
    csAspitLoad({
         selector   : "#divCopyChoriKouteihyoLayer_Meisai"
        ,name       : "asReDisplay_CopyChoriKouteihyoLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoLayerLoad_SearchMenu.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR){}
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asToggleCriteria_CopyChoriKouteihyoLayer(false);
            $("#divCopyChoriKouteihyoLayer_Message").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
        }
        ,complete   : function(jqXHR, textStatus){
            asToggleCriteria_CopyChoriKouteihyoLayer(false);
            csSetPopupSize();
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asChooseMenu_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤの選択ボタン押下処理(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asChooseMenu_CopyChoriKouteihyoLayer() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    var xlngChouriKouteiKubun = $("#hidCopyChoriKouteihyoLayer_lngChouriKouteiKubun").val() - 0;
    var xlngGyotaiCode = 0;
    var xlngTenpoCode = 0;
    switch (xlngChouriKouteiKubun) {
    case <% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>:
        xlngGyotaiCode = $("#hidCopyChoriKouteihyoLayer_lngGyotai").val();
        break;
    case <% cwStr(P_CON_CHOURI_KBN_TENPO) %>:
        xlngTenpoCode = $("#hidCopyChoriKouteihyoLayer_lngTenpoCode").val();
        break;
    }
    var xstrMenuCd      = $(this).parent().find("input.strMenuCd").val();
    var xlngNewOldKubun = $(this).parent().find("input.lngNewOldKubun").val();
    var xDataMap = {
         strLogName           : $("#strLogName").val()
        ,strSourceId          : "validate"
        ,strChouriKouteihyoId : frmCopyChoriKouteihyoLayer_TCF090.copykouteihyoid.value
        ,lngChouriKouteiKubun : xlngChouriKouteiKubun
        ,lngGyotaiCode        : xlngGyotaiCode
        ,lngTenpoCode         : xlngTenpoCode
        ,strMenuCd            : xstrMenuCd
        ,lngNewOldKubun       : xlngNewOldKubun
        ,strkouteihyoid       : "0"
    }
    csAspitAjaxJSON({
         name       : "asChooseMenu_CopyChoriKouteihyoLayer"
        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR){
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                if (json.blnExistKouteihyo) {
                    if (!confirm("現在作成されている調理工程表を複写元情報で上書きします。よろしいですか？")) {
                        return;
                    }
                    <%' ajaxWait画像を表示 '%>
                    afAjaxWaitShow()
                    xDataMap["strSourceId"] = "delete";
                    csAspitAjaxJSON({
                         name       : "asChooseMenu_CopyChoriKouteihyoLayer"
                        ,url        : "../tcf080/kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp"
                        ,data       : xDataMap
                        ,procid     : PROCID
                        ,success    : function(json, textStatus, jqXHR){
                            <%'ajaxWait画面非表示化'%>
                            afAjaxWaitHide();
                            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                                xDataMap["strkouteihyoid"] = json.strKouteihyoIdOfCopyTo;
                                asOpenPopupTCF090_CopyChoriKouteihyoLayer(xDataMap);
                            } else {
                                $("#divCopyChoriKouteihyoLayer_Message").html(json.strResultMessage);
                                $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
                            }
                        }
                        ,error      : function(jqXHR, textStatus, errorThrown){ // Ajaxエラー時処理
                            <%'ajaxWait画面非表示化'%>
                            afAjaxWaitHide();
                            <%' ajaxエラー '%>
                            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                        }
                    });
                } else {
                    if (!confirm("複写元の調理工程表をもとに作成画面を表示します。よろしいですか？")) {
                        return;
                    }
                    asOpenPopupTCF090_CopyChoriKouteihyoLayer(xDataMap);
                }
            } else {
                apblnModified_CopyChoriKouteihyoLayer = false;
                $("#divCopyChoriKouteihyoLayer_Main").html("");
                $("#divCopyChoriKouteihyoLayer_Message").html(json.strResultMessage);
                $("#divCopyChoriKouteihyoLayer_MessageBlock").show();
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown){ // Ajaxエラー時処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupTCF090_CopyChoriKouteihyoLayer
'*  機能概要    : 調理工程表の複写レイヤのTCF090ポップアップ表示処理
'*  引数        : vParameterMap : 以下の要素を持つオブジェクト
'*              :   {lngGyotaiCode  : 業態CD
'*              :   ,lngTenpoCode   : 店舗CD
'*              :   ,strMenuCd      : メニューCD
'*              :   ,lngNewOldKubun : 新旧区分(0:現、2:新)
'*              :   ,strkouteihyoid : 複写先調理工程表ID
'*              :   }
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupTCF090_CopyChoriKouteihyoLayer(vParameterMap) {
    <%'TCF090用のウィンドウOpen'%>
    if (!afWindowPopupTCF090()) {
        return;
    }
    
    frmCopyChoriKouteihyoLayer_TCF090.kouteihyoid.value = vParameterMap.strkouteihyoid;
    frmCopyChoriKouteihyoLayer_TCF090.gyotaicode.value = vParameterMap.lngGyotaiCode;
    frmCopyChoriKouteihyoLayer_TCF090.tenpocode.value = vParameterMap.lngTenpoCode;
    frmCopyChoriKouteihyoLayer_TCF090.menucode.value = vParameterMap.strMenuCd;
    frmCopyChoriKouteihyoLayer_TCF090.newoldkubun.value = vParameterMap.lngNewOldKubun;
    frmCopyChoriKouteihyoLayer_TCF090.hidStartMode.value = 2;
    frmCopyChoriKouteihyoLayer_TCF090.submit();
    apblnModified_CopyChoriKouteihyoLayer = false;
    cfClosePopup();
}
<%
    End If
%>
// -->
</script>
