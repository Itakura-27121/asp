<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 22.11.24 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 松尾
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
%>
<!--#INCLUDE FILE="../../tc/tcr120/pdf_js.asp"-->
<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
<%'ParameterObj'%>
var apListParameter;
var apBaseLayout1Parameter;
var apBaseLayout2Parameter;
<%'タイマー'%>
var apResizeTimer;
<%'編集フラグ'%>
var apblnModified;
var apblnLayerModified;
<%'その他画面固有'%>
var apContentsList;
var apLayoutInfo;
var apBeforeContentsId;
var apBackupContentsId;
var apBackupColumnLabel;
var apCurrentLayoutColumnId;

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
    apListParameter = cfCreateParameterObj("frmList");
    apBaseLayout1Parameter = cfCreateParameterObj("frmBaseLayout1");
    apBaseLayout2Parameter = cfCreateParameterObj("frmBaseLayout2");
    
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
        var $xParentTr = $("#idList_" + $(this).data("idx"));
        switch (xName) {
        case "btnSampleHonbu":               <%'『サンプル(本部)』 '%>
            asSamplePreview($xParentTr.find("input.layoutCode").val(), false);
            break;
        case "btnSampleTenpo":               <%'『サンプル(店舗)』 '%>
            asSamplePreview($xParentTr.find("input.layoutCode").val(), true);
            break;
        case "btnEdit":                 <%'『編集』 '%>
            asStartEditing($xParentTr.find("input.layoutCode").val(), false);
            break;
        case "btnCopy":                 <%'『複写』 '%>
            asStartEditing($xParentTr.find("input.layoutCode").val(), true);
            break;
        case "btnDelete":               <%'『削除』 '%>
            if (!confirm(MSG_COMF004)) {
                break;
            }
            var xLayoutCode = $xParentTr.find("input.layoutCode").val();
            <%' 削除して一覧表示部の再表示 '%>
            asBackToList(xLayoutCode);
            break;
        case "imgCmdUpdate":            <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'更新実行 '%>
            asUpdate();
            break;
        case "imgCmdPreviewHonbu":      <%'『設定したイメージを確認(本部)』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'プレビュー要求'%>
            asRequestPreview(false);
            break;
        case "imgCmdPreviewTenpo":      <%'『設定したイメージを確認(店舗)』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'プレビュー要求'%>
            asRequestPreview(true);
            break;
        case "imgCmdBackToList":        <%'『一覧表示へ戻る』（コマンド） '%>
            if (apblnModified) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            asBackToList(0);
            break;
        case "imgBtnToggleBaseLayout":  <%' 『標準レイアウト開閉ボタン』（ボタン） '%>
            asToggleBaseLayout();
            break;
        case "imgReflect_Layer": <%' 『反映ボタン』（ボタン） '%>
            asReflect_Layer();
            break;
        case "btnGotoTCF080": <%' 『調理工程表画面へ』（ボタン） '%>
            frmGotoTCF080.submit();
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
    ' レイヤを閉じる確認関数の上書き                    '
    '---------------------------------------------------'
    %>
    cfConfirmClosePopup = function() {
        if (apblnLayerModified) {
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
    $(document).on("change", "#strLayoutName, #frmBaseLayout1 input, #frmBaseLayout1 select, #frmBaseLayout2 input, #frmBaseLayout2 select", function(){
        apblnModified = true;
    });
    $(document).on("change", "#divItemDetailLayer input, #divItemDetailLayer select", function(){
        apblnLayerModified = true;
    });
    
    
    <%
    '---------------------------------------------------'
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>
    <%'レイアウトの項目'%>
    $(document).on("click", "#divBaseLayout1 .LayoutLink", function(){
        var xLayoutColumnId = "1_" + $(this).find(".columnId").val();
        asShowItemDetailLayer(xLayoutColumnId);
    });
    $(document).on("click", "#divBaseLayout2 .LayoutLink", function(){
        var xLayoutColumnId = "2_" + $(this).find(".columnId").val();
        asShowItemDetailLayer(xLayoutColumnId);
    });
    
    <%'項目一覧の表示チェックボックス'%>
    $(document).on("change", "#frmBaseLayout1 .lngDisplayFlag, #frmBaseLayout2 .lngDisplayFlag, #lngDisplayFlag_Layer", function(){
        var xLayoutColumnId = $(this).attr("id").substring("lngDisplayFlag_".length);
        asOnChangeDisplayFlag(xLayoutColumnId);
    });
    <%'項目一覧の表示内容セレクトボックス'%>
    $(document).on("change", "#frmBaseLayout1 .strContentsType, #frmBaseLayout2 .strContentsType, #strContentsType_Layer", function(){
        var xLayoutColumnId = $(this).attr("id").substring("strContentsType_".length);
        asOnChangeContentsType(xLayoutColumnId)
    });
    
    <%'表示内容オブジェクトのリスト情報の取得'%>
    try {
        apContentsList = $.parseJSON($("#jsonContentsList").text());
    } catch (e) {
        csConsoleLog(e);
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    }
    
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
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
    }
    <%'表示制御 '%>
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御・なし '%>
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asStartEditing
'*  機能概要    : 編集開始(ajax)
'*  引数        : vLayoutCode : レイアウトCD
'*              : vIsCopy     : true:複写,false:編集
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asStartEditing(vLayoutCode, vIsCopy) {
    <%' 一覧表示部を非表示 '%>
    $("#divList").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apListParameter.getDataMap();
    xDataMap["lngLayoutCode"] = vLayoutCode;
    xDataMap["strLayoutName"] = afAjaxSearch_EscapeSJIS($("#strLayoutName_" + vLayoutCode).val());
    xDataMap["blnIsCopy"] = (vIsCopy ? 1 : 0);
    asDebugShowMap(xDataMap, "asStartEditing");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asStartEditing"
        ,url        : "../tmfk80/kensakuAjax_startEditing.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asStartEditing_success // 正常系処理
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}
function asStartEditing_success(json, textStatus, jqXHR) {
    if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
        apLayoutInfo = json;
        apBeforeContentsId = {};
        apBackupContentsId = {};
        apBackupColumnLabel = {};
        <%'項目編集部への値の設定'%>
        try {
            $("#strLayoutName").val(apLayoutInfo.strLayoutName);
            for (var xColumnIdx = 0; xColumnIdx < apLayoutInfo.layoutDetail.length; xColumnIdx++) {
                var xLayoutColumnId = apLayoutInfo.lngBaseLayoutCode + "_" + apLayoutInfo.layoutDetail[xColumnIdx].strColumnId;
                apBeforeContentsId[xLayoutColumnId] = apLayoutInfo.layoutDetail[xColumnIdx].strContentsType;
                apBackupContentsId[xLayoutColumnId] = apLayoutInfo.layoutDetail[xColumnIdx].strContentsType;
                apBackupColumnLabel[xLayoutColumnId] = apLayoutInfo.layoutDetail[xColumnIdx].strColumnLabel;
                
                $("#lngDisplayFlag_" + xLayoutColumnId).prop("checked", (apLayoutInfo.layoutDetail[xColumnIdx].lngHideColumn == 0));
                asOnChangeDisplayFlag(xLayoutColumnId);
                $("#strContentsType_" + xLayoutColumnId).val(apLayoutInfo.layoutDetail[xColumnIdx].strContentsType);
                asOnChangeContentsType(xLayoutColumnId);
                $("#strColumnLabel_" + xLayoutColumnId).val(apLayoutInfo.layoutDetail[xColumnIdx].strColumnLabel);
                $("#divPosition_"+ xLayoutColumnId +" input[name=lngPosition_"+ xLayoutColumnId +"]").val([apLayoutInfo.layoutDetail[xColumnIdx].lngPosition])
                $("#lngRoundingDigit_" + xLayoutColumnId).val(apLayoutInfo.layoutDetail[xColumnIdx].lngRoundingDigit);
                $("#lngRoundingMethod_" + xLayoutColumnId).val(apLayoutInfo.layoutDetail[xColumnIdx].lngRoundingMethod);
                $("#lngOutputFormat_" + xLayoutColumnId).val(apLayoutInfo.layoutDetail[xColumnIdx].lngOutputFormat);
                $("#lngHideFromTenpo_" + xLayoutColumnId).prop("checked", (apLayoutInfo.layoutDetail[xColumnIdx].lngHideFromTenpo == 1));
                $("#lngHideIfNoInput_" + xLayoutColumnId).prop("checked", (apLayoutInfo.layoutDetail[xColumnIdx].lngHideIfNoInput == 1));
            }
        } catch (e) {
            asConsoleLog(e, "asStartEditing_success");
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            return;
        }
        <%'タイトルの編集'%>
        $("div.divTitle span.spanMainTitle").text("<% cwStr(apSpec.strTitleBrowser) %>" + (apLayoutInfo.lngLayoutCode == 0 ? "(複写)" : "(編集)"));
        
        <%'項目編集部の表示'%>
        $("#divMeisai").show();
        $("#divMeisai_Layout" + apLayoutInfo.lngBaseLayoutCode).show();
        asToggleBaseLayout(true);
        $("#imgCmdUpdate").show();
        $("#imgCmdPreviewHonbu, #imgCmdPreviewTenpo").show();
        $("#imgCmdBackToList").show();
        apblnModified = false;
    } else {
        asShowMessage(json.strResultMessage);
        if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_UPDATED_OTHER) %>) {
            <%' 一覧表示部を再表示 '%>
            asBackToList(0);
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : asToggleBaseLayout
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする、undefined:単に切替
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asToggleBaseLayout(vFlg) {
    if (!apLayoutInfo) {
        return;
    }
    var $divBaseLayout = $("#divBaseLayout" + apLayoutInfo.lngBaseLayoutCode);
    var xFlg = vFlg;
    if ($.type(vFlg) === "undefined") {
        xFlg = ($divBaseLayout.css("display") !== "block");
    }
    $divBaseLayout.toggle(xFlg);
    <%'画像を変更 '%>
    $("#imgBtnToggleBaseLayout").attr("title",(xFlg ? "標準レイアウトを閉じる" : "標準レイアウトを開く"))
                                .attr("alt",  (xFlg ? "標準レイアウトを閉じる" : "標準レイアウトを開く"))
                                .attr("src",  (xFlg ? P_CON_IMG_BTN_CLOSE : P_CON_IMG_BTN_OPEN));
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeDisplayFlag
'*  機能概要    : 表示チェックボックスの変更時処理
'*  引数        : vLayoutColumnId : 列ID（標準レイアウトCD+帳票項目ID）
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeDisplayFlag(vLayoutColumnId) {
    var xChecked = ($("#lngDisplayFlag_" + vLayoutColumnId).prop("checked"));
    
    $("#strContentsType_" + vLayoutColumnId).prop("disabled", !xChecked);
    $("#strColumnLabel_" + vLayoutColumnId).prop("disabled", !xChecked);
    $("#divPosition_"+ vLayoutColumnId +" input.lngPosition").prop("disabled", !xChecked);
    $("#lngRoundingDigit_" + vLayoutColumnId).prop("disabled", !xChecked);
    $("#lngRoundingMethod_" + vLayoutColumnId).prop("disabled", !xChecked);
    $("#lngOutputFormat_" + vLayoutColumnId).prop("disabled", !xChecked);
    $("#lngHideFromTenpo_" + vLayoutColumnId).prop("disabled", !xChecked);
    $("#lngHideIfNoInput_" + vLayoutColumnId).prop("disabled", !xChecked);
    
    <%'使用食材情報ラベルは対応項目に連動'%>
    var LINKAGE_LAYOUT_COLUMN_ID_LIST_OF_1_R05_00 = ["1_R06_02", "1_R06_04", "1_R06_05", "1_R06_06", "1_R06_07"];
    var LINKAGE_LAYOUT_COLUMN_ID_LIST_OF_2_R05_00 = ["2_R06_01", "2_R06_02", "2_R06_03", "2_R06_04", "2_R06_05", "2_R06_06", "2_R06_07", "2_R06_08"];
    if ($.inArray(vLayoutColumnId, LINKAGE_LAYOUT_COLUMN_ID_LIST_OF_1_R05_00) >= 0) {
        var xChecked = false;
        $.each(LINKAGE_LAYOUT_COLUMN_ID_LIST_OF_1_R05_00, function() {
            if ($("#lngDisplayFlag_" + this).prop("checked")) {xChecked = true; return false;}
        })
        $("#lngDisplayFlag_1_R05_00").prop("checked", xChecked);
        asOnChangeDisplayFlag("1_R05_00");
    }
    if ($.inArray(vLayoutColumnId, LINKAGE_LAYOUT_COLUMN_ID_LIST_OF_2_R05_00) >= 0) {
        var xChecked = false;
        $.each(LINKAGE_LAYOUT_COLUMN_ID_LIST_OF_2_R05_00, function() {
            if ($("#lngDisplayFlag_" + this).prop("checked")) {xChecked = true; return false;}
        })
        $("#lngDisplayFlag_2_R05_00").prop("checked", xChecked);
        asOnChangeDisplayFlag("2_R05_00");
    }
    <%'調理工程ラベルは対応項目に連動'%>
    if (vLayoutColumnId == "1_R09_01" || vLayoutColumnId == "1_R09_02") {
        $("#lngDisplayFlag_1_R07_00").prop("checked", ($("#lngDisplayFlag_1_R09_01").prop("checked")
                                                    || $("#lngDisplayFlag_1_R09_02").prop("checked")));
        asOnChangeDisplayFlag("1_R07_00");
    }
    if (vLayoutColumnId == "2_R09_01" || vLayoutColumnId == "2_R09_02") {
        $("#lngDisplayFlag_2_R07_00").prop("checked", ($("#lngDisplayFlag_2_R09_01").prop("checked")
                                                    || $("#lngDisplayFlag_2_R09_02").prop("checked")));
        asOnChangeDisplayFlag("2_R07_00");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeContentsType
'*  機能概要    : 表示内容セレクトの変更時処理
'*  引数        : vLayoutColumnId : 列ID（標準レイアウトCD+帳票項目ID）
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeContentsType(vLayoutColumnId) {
    var xCurrentLayoutColumnId;
    if (vLayoutColumnId == "Layer") {
        xCurrentLayoutColumnId = apCurrentLayoutColumnId;
    } else {
        xCurrentLayoutColumnId = vLayoutColumnId;
    }
    var xDisplay = $("#strContentsType_" + vLayoutColumnId).css("display");
    var xContentsId;
    if (xDisplay && xDisplay.match(/block/)) {
        xContentsId = $("#strContentsType_" + vLayoutColumnId).val();
    } else {
        xContentsId = $("#strContentsType_" + xCurrentLayoutColumnId).val();
    }
    var xContentsInfo = apContentsList[xCurrentLayoutColumnId][xContentsId];
    var $strColumnLabel = $("#strColumnLabel_" + vLayoutColumnId);
    if ($strColumnLabel.val() == "" ||
        $strColumnLabel.val() == apContentsList[xCurrentLayoutColumnId][apBeforeContentsId[xCurrentLayoutColumnId]].defaultColumnLabel ||
        ($strColumnLabel.val() == apBackupColumnLabel[xCurrentLayoutColumnId] && xContentsId == apBackupContentsId[xCurrentLayoutColumnId])) {
        $strColumnLabel.val(xContentsInfo.defaultColumnLabel);
    }
    switch(xContentsInfo.formatType) {
    case 0: //書式なし
        $("#divRounding_" + vLayoutColumnId).hide();
        $("#divOutputFormat_" + vLayoutColumnId).hide();
        break;
    case 1: //日時書式可
        $("#divRounding_" + vLayoutColumnId).hide();
        $("#divOutputFormat_" + vLayoutColumnId).show();
        $("#lngOutputFormat_" + vLayoutColumnId).html($("#lngOutputFormat_EnableDateTimeFormat").html());
        break;
    case 2: //日付書式可
        $("#divRounding_" + vLayoutColumnId).hide();
        $("#divOutputFormat_" + vLayoutColumnId).show();
        $("#lngOutputFormat_" + vLayoutColumnId).html($("#lngOutputFormat_EnableDateFormat").html());
        break;
    case 3: //端数処理可
        $("#divRounding_" + vLayoutColumnId).show();
        $("#divOutputFormat_" + vLayoutColumnId).hide();
        $("#lngRoundingDigit_" + vLayoutColumnId).val(<% cwStr(P_CON_ROUNDING_DIGIT_0) %>);
        $("#lngRoundingMethod_" + vLayoutColumnId).val(<% cwStr(G_CON_HASU_SHORI_METHOD_ROUND) %>);
        break;
    }
    $("#divPosition_"+ vLayoutColumnId +" input.lngPosition").val([xContentsInfo.defaultPosition]);
    
    apBeforeContentsId[xCurrentLayoutColumnId] = xContentsId;
}


<%
'************************************************************************
'*  JS関数名    : asValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : vSuccessful : 成功時に実行する処理(省略可)
'*              : vFailed     : エラー時に実行する処理(省略可)
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asValidateInput(vSuccessful, vFailed){
    <%'レイアウト名：必須チェック・全角文字数チェック(60)'%>
    var $obj = $("#strLayoutName");
    if (!cfValidateIsBlank_jQueryObj($obj, "レイアウト名")) {
        if (vFailed) vFailed();
        return;
    }
    if (!cfValidateZenkakuLength_jQueryObj($obj, 60)) {
        if (vFailed) vFailed();
        return;
    }
    
    <%'レイアウト名：重複チェック'%>
    var xDataMap = apListParameter.getDataMap();
    xDataMap["lngLayoutCode"] = apLayoutInfo.lngLayoutCode;
    xDataMap["strLayoutName"] = afAjaxSearch_EscapeSJIS($("#strLayoutName").val());
    csAspitAjaxJSON({
         name       : "asValidateInput"
        ,url        : "../tmfk80/kensakuAjax_verifyDuplication.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode != <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                alert(json.strResultMessage);
                csFocus($obj);
                if (vFailed) vFailed();
                return;
            }
            
            var xArray = [];
            var xExit = false;
            
            <%'表示内容：重複チェック'%>
            $("#frmBaseLayout" + apLayoutInfo.lngBaseLayoutCode + " select.strContentsType").each(function() {
                $obj = $(this);
                if (!$obj.prop("disabled")) {
                    var xstrContentsType = $obj.val();
                    if ($.inArray(xstrContentsType, xArray) >= 0) {
                        alert("表示内容の選択に重複があります。");
                        csFocus($obj);
                        xExit = true;
                        return false;
                    }
                    xArray.push(xstrContentsType);
                    return true;
                }
            });
            if (xExit) {
                return;
            }
            
            <%'帳票項目名：必須チェック(??)・全角文字数チェック(??)'%>
            $("#frmBaseLayout" + apLayoutInfo.lngBaseLayoutCode + " input.strColumnLabel").each(function() {
                $obj = $(this);
                var xName = "No" + $obj.parent().parent().find("input.lngColNumber").val() + "の帳票項目名";
                cfValidateSQL_jQueryObj($obj);
                if ($obj.prop("required")) {
                    if (!$obj.prop("disabled")) {
                        if (!cfValidateIsBlank_jQueryObj($obj, xName)) {
                            if (vFailed) vFailed();
                            xExit = true;
                            return false;
                        }
                    }
                }
                if (!$obj.prop("disabled")) {
                    if (!cfValidateZenkakuLength_jQueryObj($obj, $obj.attr("maxlength")-0, xName)) {
                        if (vFailed) vFailed();
                        xExit = true;
                        return false;
                    }
                    
                    return true;
                }
            });
            if (xExit) {
                return;
            }
            
            <%'検証全てＯＫ'%>
            if (vSuccessful) {
                vSuccessful();
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asUpdate
'*  機能概要    : 更新処理(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asUpdate() {
    asValidateInput(function(){
        <%'"更新してよろしいですか？"'%>
        if (!confirm(MSG_COMF003)) {
            return;
        }
        <%' 項目編集部とコマンドボタンを非表示 '%>
        $("#divMeisai").hide();
        $("#divMeisai_Layout1").hide();
        $("#divMeisai_Layout2").hide();
        $("#imgCmdUpdate").hide();
        $("#imgCmdPreviewHonbu, #imgCmdPreviewTenpo").hide();
        $("#imgCmdBackToList").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow()
        <%'パラメータ取得 '%>
        var xDataMap;
        switch (apLayoutInfo.lngBaseLayoutCode) {
        case 1:
            xDataMap = apBaseLayout1Parameter.getDataMap();
            break;
        case 2:
            xDataMap = apBaseLayout2Parameter.getDataMap();
            break;
        }
        xDataMap["lngLayoutCode"] = apLayoutInfo.lngLayoutCode;
        xDataMap["strLayoutName"] = afAjaxSearch_EscapeSJIS($("#strLayoutName").val());
        xDataMap["lngBaseLayoutCode"] = apLayoutInfo.lngBaseLayoutCode;
        xDataMap["strWorkCreateDate"] = apLayoutInfo.strWorkCreateDate;
        asDebugShowMap(xDataMap, "asUpdate");
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
             name       : "asUpdate"
            ,url        : "../tmfk80/kensakuAjax_update.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                asShowMessage(json.strResultMessage);
                <%' 一覧表示部を再表示 '%>
                asBackToList(0);
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                <%' ajaxWait画面非表示化 '%>
                afAjaxWaitHide();
            }
        });
    });
}


<%'
'************************************************************************
'*  JS関数名    : asSamplePreview
'*  機能概要    : サンプル(ajax)
'*  引数        : vLayoutCode : レイアウトCD
'*              : vIsTenpo    : 店舗の場合true
'*  備考        : 実装は「(TCR120)調理工程表出力」。
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asSamplePreview(vLayoutCode, vIsTenpo) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apListParameter.getDataMap();
    xDataMap["lngLayoutCode"] = vLayoutCode;
    xDataMap["strLayoutName"] = afAjaxSearch_EscapeSJIS($("#strLayoutName_" + vLayoutCode).val());
    asDebugShowMap(xDataMap, "asSamplePreview");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asSamplePreview"
        ,url        : "../tmfk80/kensakuAjax_requestPreview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%' プレビュー要求 '%>
                asTCR120_Preview({procid : PROCID, strWorkCreateDate : json.strWorkCreateDate, blnIsTenpo : vIsTenpo});
            } else {
                <%' ajaxエラー '%>
                asShowMessage(json.strResultMessage);
                if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_UPDATED_OTHER) %>) {
                    <%' 一覧表示部を再表示 '%>
                    asBackToList(0);
                } else {
                    <%' ajaxWait画面非表示化 '%>
                    afAjaxWaitHide();
                }
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asRequestPreview
'*  機能概要    : 設定したイメージを確認要求(ajax)
'*  引数        : vIsTenpo    : 店舗の場合true
'*  備考        : 実装は「(TCR120)調理工程表出力」。
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asRequestPreview(vIsTenpo) {
    asValidateInput(function(){
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow()
        <%'パラメータ取得 '%>
        var xDataMap;
        switch (apLayoutInfo.lngBaseLayoutCode) {
        case 1:
            xDataMap = apBaseLayout1Parameter.getDataMap();
            break;
        case 2:
            xDataMap = apBaseLayout2Parameter.getDataMap();
            break;
        }
        xDataMap["lngLayoutCode"] = apLayoutInfo.lngLayoutCode;
        xDataMap["strLayoutName"] = afAjaxSearch_EscapeSJIS($("#strLayoutName").val());
        xDataMap["lngBaseLayoutCode"] = apLayoutInfo.lngBaseLayoutCode;
        xDataMap["strWorkCreateDate"] = apLayoutInfo.strWorkCreateDate;
        asDebugShowMap(xDataMap, "asRequestPreview");
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
             name       : "asRequestPreview"
            ,url        : "../tmfk80/kensakuAjax_requestPreview.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%' プレビュー要求 '%>
                    asTCR120_Preview({procid : PROCID, strWorkCreateDate : apLayoutInfo.strWorkCreateDate, blnIsTenpo : vIsTenpo});
                } else {
                    <%' ajaxエラー '%>
                    asShowMessage(json.strResultMessage);
                    <%' ajaxWait画面非表示化 '%>
                    afAjaxWaitHide();
                }
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                <%' ajaxWait画面非表示化 '%>
                afAjaxWaitHide();
            }
        });
    });
}


<%'
'************************************************************************
'*  JS関数名    : asBackToList
'*  機能概要    : 一覧表示部の再表示(ajax)
'*  引数        : ByVal vDeleteLayoutCode : 削除レイアウトCD
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asBackToList(vDeleteLayoutCode) {
    <%' 項目編集部とコマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("#divMeisai_Layout1").hide();
    $("#divMeisai_Layout2").hide();
    $("#imgCmdUpdate").hide();
    $("#imgCmdPreviewHonbu, #imgCmdPreviewTenpo").hide();
    $("#imgCmdBackToList").hide();
    if ($("#imgAjaxWait").css("display") == "block") {
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow();
    }
    <%'パラメータ取得 '%>
    var xDataMap = apListParameter.getDataMap();
    if (vDeleteLayoutCode) {
        xDataMap["lngLayoutCode"] = vDeleteLayoutCode;
        xDataMap["strLayoutName"] = afAjaxSearch_EscapeSJIS($("#strLayoutName_" + vDeleteLayoutCode).val());
    } else {
        xDataMap["lngLayoutCode"] = 0;
        xDataMap["strLayoutName"] = "";
    }
    asDebugShowMap(xDataMap, "asBackToList");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divList"
        ,name       : "asBackToList"
        ,url        : "../tmfk80/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidListResultCode").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%'一覧表示部の表示'%>
                $("#divList").show();
                var xMessage = $("#hidResultMessage").val();
                if (xMessage) {
                    asShowMessage(xMessage);
                }
                apblnModified = false;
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
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'タイトルの編集'%>
            $("div.divTitle span.spanMainTitle").text("<% cwStr(apSpec.strTitleBrowser) %>");
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}



<%
'************************************************************************
'*  JS関数名    : asShowItemDetailLayer
'*  機能概要    : 調理工程表項目詳細レイヤ表示処理
'*  引数        : vLayoutColumnId : 列ID（標準レイアウトCD+帳票項目ID）
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asShowItemDetailLayer(vLayoutColumnId){
    apCurrentLayoutColumnId = vLayoutColumnId;
    
    var xlngColNumber = $("#lngColNumber_" + apCurrentLayoutColumnId).val();
    var xblnDisplayFlag = $("#lngDisplayFlag_" + apCurrentLayoutColumnId).prop("checked");
    var xblnDisplayDisabled = $("#lngDisplayFlag_" + apCurrentLayoutColumnId).prop("disabled");
    var xstrColumnLabel = $("#strColumnLabel_" + apCurrentLayoutColumnId).val();
    var xDisplay;
    asConsoleLog("apCurrentLayoutColumnId=" + apCurrentLayoutColumnId + ", ColNumber=" + xlngColNumber + ", DisplayFlag=" + xblnDisplayFlag + ", ColumnLabel=" + xstrColumnLabel, "asShowItemDetailLayer")
    
    <%'項目No'%>
    $("#lngColNumber_Layer").text(xlngColNumber);
    <%'表示'%>
    $("#lngDisplayFlag_Layer").prop("checked", xblnDisplayFlag);
    $("#lngDisplayFlag_Layer").prop("disabled", xblnDisplayDisabled);
    asOnChangeDisplayFlag("Layer");
    
    <%'表示内容'%>
    xDisplay = $("#strContentsType_" + apCurrentLayoutColumnId).css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#strContentsType_Layer").html($("#strContentsType_" + apCurrentLayoutColumnId).html());
        $("#strContentsType_Layer").val($("#strContentsType_" + apCurrentLayoutColumnId).val());
        $("#strContentsType_Layer").show();
        $("#lblContentsType_Layer").text("");
        $("#lblContentsType_Layer").hide();
    } else {
        $("#strContentsType_Layer").html("");
        $("#strContentsType_Layer").hide();
        $("#lblContentsType_Layer").text($("#lblContentsType_" + apCurrentLayoutColumnId).text());
        $("#lblContentsType_Layer").show();
    }
    asOnChangeContentsType("Layer");
    
    <%'帳票項目名'%>
    xDisplay = $("#strColumnLabel_" + apCurrentLayoutColumnId).css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#strColumnLabel_Layer").val(xstrColumnLabel);
        $("#strColumnLabel_Layer").attr("maxlength", $("#strColumnLabel_" + apCurrentLayoutColumnId).attr("maxlength"));
        $("#strColumnLabel_Layer").prop("required", $("#strColumnLabel_" + apCurrentLayoutColumnId).prop("required"));
        $("#strColumnLabel_Layer").show();
    } else {
        $("#strColumnLabel_Layer").val("");
        $("#strColumnLabel_Layer").prop("required", false);
        $("#strColumnLabel_Layer").hide();
    }
    <%'表示位置'%>
    xDisplay = $("#divPosition_" + apCurrentLayoutColumnId).css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#divPosition_Layer input.lngPosition").val([$("#divPosition_"+ apCurrentLayoutColumnId +" input.lngPosition:checked").val()]);
        $("#divPosition_Layer").show();
    } else {
        $("#divPosition_Layer input.lngPosition").prop("checked", false);
        $("#divPosition_Layer").hide();
    }
    <%'端数処理'%>
    xDisplay = $("#divRounding_" + apCurrentLayoutColumnId).css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngRoundingDigit_Layer").val($("#lngRoundingDigit_" + apCurrentLayoutColumnId).val());
        $("#lngRoundingMethod_Layer").val($("#lngRoundingMethod_" + apCurrentLayoutColumnId).val());
        $("#divRounding_Layer").show();
    } else {
        $("#divRounding_Layer").hide();
    }
    <%'出力形式'%>
    xDisplay = $("#divOutputFormat_" + apCurrentLayoutColumnId).css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngOutputFormat_Layer").val($("#lngOutputFormat_" + apCurrentLayoutColumnId).val());
        $("#divOutputFormat_Layer").show();
    } else {
        $("#divOutputFormat_Layer").hide();
    }
    <%'店舗への表示'%>
    xDisplay = $("#divHideFromTenpo_" + apCurrentLayoutColumnId).css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngHideFromTenpo_Layer").prop("checked",  $("#lngHideFromTenpo_" + apCurrentLayoutColumnId).prop("checked"));
        $("#divHideFromTenpo_Layer").show();
    } else {
        $("#lngHideFromTenpo_Layer").prop("checked", false);
        $("#divHideFromTenpo_Layer").hide();
    }
    <%'未入力時の表示'%>
    xDisplay = $("#divHideIfNoInput_" + apCurrentLayoutColumnId).css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngHideIfNoInput_Layer").prop("checked",  $("#lngHideIfNoInput_" + apCurrentLayoutColumnId).prop("checked"));
        $("#divHideIfNoInput_Layer").show();
    } else {
        $("#lngHideIfNoInput_Layer").prop("checked", false);
        $("#divHideIfNoInput_Layer").hide();
    }
    
    <%'調理工程表項目詳細レイヤを表示'%>
    apblnLayerModified = false;
    asShowLayer("divItemDetailLayer");
}


<%
'************************************************************************
'*  JS関数名    : asReflect_Layer
'*  機能概要    : 反映処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asReflect_Layer(){
    var xDisplay;
    
    <%'表示内容：重複チェック'%>
    xDisplay = $("#strContentsType_Layer").css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        var xArray = [];
        $("#frmBaseLayout" + apLayoutInfo.lngBaseLayoutCode + " select.strContentsType").each(function() {
            var $obj = $(this);
            if (!$obj.prop("disabled") && $obj.attr("id") != ("strContentsType_" + apCurrentLayoutColumnId)) {
                xArray.push($obj.val());
            }
        });
        var $obj = $("#strContentsType_Layer");
        if (!$obj.prop("disabled")) {
            if ($.inArray($obj.val(), xArray) >= 0) {
                alert("表示内容の選択に重複があります。");
                csFocus($obj);
                return;
            }
        }
    }
    <%'帳票項目名：必須チェック(??)・全角文字数チェック(??)'%>
    var $obj = $("#strColumnLabel_Layer");
    cfValidateSQL_jQueryObj($obj);
    if (!$obj.prop("disabled") && $obj.css("display").match(/block/)) {
        if ($obj.prop("required")) {
            if (!cfValidateIsBlank_jQueryObj($obj, "帳票項目名")) {
                return;
            }
        }
        if (!cfValidateZenkakuLength_jQueryObj($obj, $obj.attr("maxlength")-0, "帳票項目名")) {
            return;
        }
    }
    
    <%'表示'%>
    $("#lngDisplayFlag_" + apCurrentLayoutColumnId).prop("checked", $("#lngDisplayFlag_Layer").prop("checked"));
    asOnChangeDisplayFlag(apCurrentLayoutColumnId);
    
    <%'表示内容'%>
    xDisplay = $("#strContentsType_Layer").css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#strContentsType_" + apCurrentLayoutColumnId).val($("#strContentsType_Layer").val());
    }
    asOnChangeContentsType(apCurrentLayoutColumnId);
    
    <%'帳票項目名'%>
    $("#strColumnLabel_" + apCurrentLayoutColumnId).val($("#strColumnLabel_Layer").val());
    <%'表示位置'%>
    xDisplay = $("#divPosition_Layer").css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#divPosition_"+ apCurrentLayoutColumnId +" input.lngPosition").val([$("#divPosition_Layer input.lngPosition:checked").val()]);
    }
    <%'端数処理'%>
    xDisplay = $("#divRounding_Layer").css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngRoundingDigit_" + apCurrentLayoutColumnId).val($("#lngRoundingDigit_Layer").val());
        $("#lngRoundingMethod_" + apCurrentLayoutColumnId).val($("#lngRoundingMethod_Layer").val());
    }
    <%'出力形式'%>
    xDisplay = $("#divOutputFormat_Layer").css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngOutputFormat_" + apCurrentLayoutColumnId).val($("#lngOutputFormat_Layer").val());
    }
    <%'店舗への表示'%>
    xDisplay = $("#divHideFromTenpo_Layer").css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngHideFromTenpo_" + apCurrentLayoutColumnId).prop("checked", $("#lngHideFromTenpo_Layer").prop("checked"));
    }
    <%'未入力時の表示'%>
    xDisplay = $("#divHideIfNoInput_Layer").css("display");
    if (xDisplay && xDisplay.match(/block/)) {
        $("#lngHideIfNoInput_" + apCurrentLayoutColumnId).prop("checked", $("#lngHideIfNoInput_Layer").prop("checked"));
    }
    apblnLayerModified = false;
    apblnModified = true;
    
    <%'レイヤを閉じる'%>
    cfClosePopup();
}


// -->
</script>
<%
End Sub
%>
