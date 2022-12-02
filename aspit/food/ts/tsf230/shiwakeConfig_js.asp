<!-- shiwakeConfig_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : shiwakeConfig_js.asp
'*  機能概要    : 会計連携ダウンロード：売上・小口現金仕訳設定画面JavaScript
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************

Sub asCreateShiwakeConfigJavascriptHtml()
'************************************************************************
'*  関数名      : Sub asCreateShiwakeConfigJavascriptHtml
'*  機能概要    : 売上・小口現金仕訳設定のJavaScript定義
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
%>
var P_CON_OUTPUT_TYPE_MULTI = 0
var P_CON_OUTPUT_TYPE_SINGLE = 1
var P_CON_METHOD_LIST   = 0
var P_CON_METHOD_CREATE = 0
var P_CON_METHOD_SHOW   = 1
var P_CON_METHOD_INSERT = 2
var P_CON_METHOD_UPDATE = 3
var layerLevel = 0;
var requireConfirm1 = false;
var requireConfirm2 = false;

//初期実行
$(function() {
    var intDisplayCount = csLoadCookie("DisplayCount", 10);
    $("#intDisplayCount").val(intDisplayCount);
    // Ajaxエンコーディング用Javascriptの読み込み
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
    // 閉じる前の確認関連
    cfConfirmClosePopup = function() {
        var flag = true;
        switch (layerLevel) {
        case 1:
            if (requireConfirm1) {
                flag = confirm(MSG_COMF010);
            }
            break;
        case 2:
            if (requireConfirm2) {
                flag = confirm(MSG_COMF010);
            }
            break;
        }
        if (flag) {
            layerLevel--;
        }
        return flag;
    };
    cfPostOpenPopupAtLevel = function(vIdPopupLayer, vLayerLevel, vLayerTop, vLayerLeft) {
        layerLevel = vLayerLevel;
        switch (layerLevel) {
        case 1:
            requireConfirm1 = false;
            break;
        case 2:
            requireConfirm2 = false;
            break;
        }
    };
});

/**
 * 検索条件入力部の表示切替
 */
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}

/**
 * 検索条件入力部の表示設定
 *
 * @param {boolean} vFlg : true:表示する、false:非表示にする
 */
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    if (vFlg) {
        $("#idSearchLayer").attr("title","検索条件を閉じる")
                           .attr("alt","検索条件を閉じる")
                           .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>");
                           
    } else {
        $("#idSearchLayer").attr("title","検索条件を開く")
                           .attr("alt","検索条件を開く")
                           .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>");
    }
}

/**
 * 検索ボタン押下時の処理
 *
 * 店舗検索明細画面を読み込む。
 */
function asOnClickActionSearch() {
    var xDisplayCount = $("#intDisplayCount").val();
    var xTenpoList = $("#idTenpoSelector").val() || [];
    if (xTenpoList.length == 0) {
        alert(cfReplaceMessage(MSG_ERR001, "店舗"));
        $("#idTenpoSelector").focus();
        return;
    } else {
        xTenpoList = xTenpoList.join(",");
    }
    var xExistsFilter = $("#frmKensaku input[name='rdoExistsFilter']:checked").val();
    var xKitenDay = $("#idSelect_Common_KitenDay").val();
    // Cookie保存
    csSaveCookie("DisplayCount", xDisplayCount);
    // 送信データ
    var xData = {
        intDisplayCount : xDisplayCount,
        arrTenpoList    : xTenpoList,
        intExistsFilter : xExistsFilter,
        strKitenDay     : xKitenDay
    };
    // 店舗検索明細画面読み込み
    asLoadMeisai(xData);
}

/**
 * 明細の画面遷移処理
 *
 * @param {object} vObj イベント発生元オブジェクト
 */
function asReDisplay_MeisaiSearch(vObj) {
    var xDisplayCount = $("#selShiwakeConfig_MeisaiDisplayCount").val() - 0;
    var xTenpoList = $("#hidShiwakeConfig_TenpoList").val();
    var xExistsFilter = $("#hidShiwakeConfig_ExistsFilter").val();
    var xKitenDay = $("#idSelect_Common_KitenDay").val();
    var xRcdNumber = xDisplayCount * ($("#selShiwakeConfig_MeisaiCurrentPage").val() - 0);
    var xPageHoukou = 2;
    if (vObj != undefined) {
        switch (vObj.id) {
        case "imgShiwakeConfig_MeisaiPagePrev2":    <%'先頭ページに戻る'%>
            xPageHoukou = 2;
            xRcdNumber = xDisplayCount;
            break;
        case "imgShiwakeConfig_MeisaiPagePrev":     <%'前ページに戻る'%>
            xPageHoukou = 2;
            xRcdNumber = $("#hidShiwakeConfig_MeisaiRcdNumber").val();
            break;
        case "selShiwakeConfig_MeisaiCurrentPage":  <%'指定ページへ移動'%>
            xPageHoukou = 2;
            xRcdNumber = xDisplayCount * ($("#selShiwakeConfig_MeisaiCurrentPage").val() - 0);
            break;
        case "imgShiwakeConfig_MeisaiPageNext":     <%'次ページに進む'%>
            xPageHoukou = 1;
            xRcdNumber = $("#hidShiwakeConfig_MeisaiRcdNumber").val();
            break;
        case "imgShiwakeConfig_MeisaiPageNext2":    <%'最終ページに進む'%>
            xPageHoukou = 2;
            xRcdNumber = xDisplayCount * ($("#hidShiwakeConfig_MeisaiMaxPage").val() - 0);
            break;
        case "selShiwakeConfig_MeisaiDisplayCount": <%'表示件数変更'%>
            xPageHoukou = 2;
            xRcdNumber = xDisplayCount;
            break;
        }
    }
    // 送信データ
    var xData = {
        intDisplayCount : xDisplayCount,
        arrTenpoList    : xTenpoList,
        intExistsFilter : xExistsFilter,
        strKitenDay     : xKitenDay,
        lngPageHoukou   : xPageHoukou,
        lngRcdNumber    : xRcdNumber
    };
    // 店舗検索明細画面読み込み
    asLoadMeisai(xData);
}

/**
 * 店舗検索明細画面読み込み処理。
 *
 * @param {object} vData 送信データ
 */
function asLoadMeisai(vData) {
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 明細load
    $("#divMeisai").hide();
    $("#divMeisai").load(
        "../tsf230/shiwakeConfig_loadMeisai.asp",
        vData,
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status == "success") {
                switch ($("#hidShiwakeConfig_ResultCode").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    //検索条件を非表示
                    asToggleDivKensaku(false);
                    //明細部表示
                    $("#divMeisai").show();
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                    //データ無し
                    afShowMessage("<%= MSG_INF007 %>");
                    break;
                default:
                    //エラー
                    afShowMessage("<%= MSG_ERR001 %>");
                    break;
                }
            } else {
                //エラー
                afShowMessage("<%= MSG_ERR001%>");
                <%If apblnDegugMode Then%>
                //エラー内容を明細部に表示
                $("#divMeisai").html(text);
                $("#divMeisai").show();
                <%End If%>
                if (window.console) {
                    window.console.log(text);
                }
            }
            //待ち合わせ画像を非表示化
            afAjaxWaitHide();
        }
    );
}

/**
 * 売上・小口現金仕訳設定 設定一覧レイヤの読み込み処理
 *
 * @param {number} vTenpoCode 店舗CD
 * @param {boolean} vAlreadyOpen レイヤがすでに開いている場合true
 */
function asLoadLayerList(vTenpoCode, vAlreadyOpen) {
    var xData = {
        intMethod    : P_CON_METHOD_LIST,
        lngTenpoCode : vTenpoCode
    };
    window.console.log("asLoadLayerList()", xData);
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定一覧レイヤload
    $("#divShiwakeConfigLayerList").html("");
    $("#divShiwakeConfigLayerList").load(
        "../tsf230/shiwakeConfig_loadLayer1List.asp",
        xData,
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status == "success") {
                asToggleDivKensaku(false);
                if (!vAlreadyOpen) {
                    //設定一覧レイヤ表示
                    cfOpenPopupAtLevel("divShiwakeConfigLayerList", 1);
                    $("#divShiwakeConfigLayerList input, #divShiwakeConfigLayerList select").change(function() {
                        requireConfirm1 = true;
                    });
                }
            } else {
                //エラー
                afShowMessage("<%= MSG_ERR001%>");
                <%If apblnDegugMode Then%>
                //エラー内容を明細部に表示
                $("#divMeisai").html(text);
                $("#divMeisai").show();
                <%End If%>
                if (window.console) {
                    window.console.log(text);
                }
            }
            //待ち合わせ画像を非表示化
            afAjaxWaitHide();
        }
    );
}

/**
 * 設定一覧レイヤの「売上データの出力」変更時の処理
 */
function onChangeOutputType() {
    $("#txtShiwakeConfigLayer1ListShokuchiCode").prop("disabled", $("#tblShiwakeConfigLayer1ListHeader input[name='rdoOutputType']:checked").val() == P_CON_OUTPUT_TYPE_MULTI);
}

/**
 * 全選択ボタン・全選択解除ボタン押下処理
 *
 * @param {boolean} vFlag true:全選択、false:全選択解除
 */
function onClickShiwakeConfig_CheckAll(vFlag) {
    $("#tblShiwakeConfigLayer1ListMeisai input.deleteFlag").prop("checked", vFlag);
}


/**
 * 設定一覧レイヤの保存ボタン押下処理
 */
function onClickShiwakeConfig_ListSave() {
    var xSaveMethod = P_CON_METHOD_UPDATE;
    var xTenpoCode = $("#hidShiwakeConfigLayer1List_TenpoCode").val() - 0;
    var $deleteList = $("#tblShiwakeConfigLayer1ListMeisai input.deleteFlag:checked");
    //売上データの出力，諸口コード
    var xOutputType, xShokuchiCode;
    xOutputType = $("#tblShiwakeConfigLayer1ListHeader input[name='rdoOutputType']:checked").val() - 0;
    if (xOutputType === P_CON_OUTPUT_TYPE_SINGLE) {
        //諸口コード：必須チェック、コードチェック、数値4桁チェック
        var $obj = $("#txtShiwakeConfigLayer1ListShokuchiCode");
        if (!cfValidateIsBlank_jQueryObj($obj, "諸口コード")) {
            return;
        }
        if (!cfValidateIsCode_jQueryObj($obj, 1, "諸口コード")) {
            return;
        }
        if (!cfValidateIsNumeric2_jQueryObj($obj, 4, 0, "諸口コード")) {
            return;
        }
        xShokuchiCode = $obj.val() - 0;
    } else {
        xShokuchiCode = 0;
    }
    //削除チェック
    var xDeleteCount = $deleteList.length;
    var xData = {
        intMethod       : xSaveMethod,
        lngTenpoCode    : xTenpoCode,
        intOutputType   : xOutputType,
        lngShokuchiCode : xShokuchiCode,
        lngDeleteCount  : xDeleteCount,
    }
    if (xDeleteCount > 0) {
        if (!confirm(MSG_COMF004)) {
            return;
        }
        var xIdx = 0;
        $deleteList.each(function() {
            xData["intMeisaiKubun_" + xIdx] = $(this).data("meisai-kubun");
            xData["intDataSource_" + xIdx] = $(this).data("data-source");
            xData["lngSettingItem_" + xIdx] = $(this).data("setting-item");
            xIdx++;
        });
    }
    window.console.log("onClickShiwakeConfig_ListSave()", xData);
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // メッセージをクリア
    $("#divShiwakeConfigLayer1ListMessage").html("");
    $("#divShiwakeConfigLayer1ListMessageBlock").hide();
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定一覧レイヤload
    $("#divShiwakeConfigLayerList").load(
        "../tsf230/shiwakeConfig_loadLayer1List.asp",
        xData,
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status !== "success") {
                //エラー
                $("#divShiwakeConfigLayer1ListMessage").html("<%= MSG_ERR001%>");
                $("#divShiwakeConfigLayer1ListMessageBlock").show();
                $("#divShiwakeConfigLayerList .container").html("");
                if (window.console) {
                    window.console.log(text);
                }
            }
            if ($("#hidShiwakeConfigLayer1List_ResultCode").val() == <%=G_CON_RESULT_CODE_SUCCESSFUL%> && $("#hidShiwakeConfigLayer1List_Method").val() == xSaveMethod) {
                requireConfirm1 = false;
                asReDisplay_MeisaiSearch();
            } else {
                //待ち合わせ画像を非表示化
                afAjaxWaitHide();
            }
        }
    );
}

/**
 * 売上・小口現金仕訳設定 設定編集レイヤの読み込み処理
 *
 * @param {number} vRowNumber   明細区分
 * @param {number} vDataSource  金券クーポン釣有無の取得先
 * @param {number} vSettingItem 設定項目CD
 */
function asLoadLayerEdit(vMeisaiKubun, vDataSource, vSettingItem) {
    var xMethod = vMeisaiKubun === 0 ? P_CON_METHOD_CREATE : P_CON_METHOD_SHOW;
    if (xMethod === P_CON_METHOD_CREATE) {
        if ($("#tblShiwakeConfigLayer1ListHeader input[name='rdoOutputType']:checked").val() - 0 === P_CON_OUTPUT_TYPE_SINGLE) {
            //諸口コード：必須チェック、コードチェック、数値4桁チェック
            var $obj = $("#txtShiwakeConfigLayer1ListShokuchiCode");
            if (!cfValidateIsBlank_jQueryObj($obj, "諸口コード")) {
                return;
            }
            if (!cfValidateIsCode_jQueryObj($obj, 1, "諸口コード")) {
                return;
            }
            if (!cfValidateIsNumeric2_jQueryObj($obj, 4, 0, "諸口コード")) {
                return;
            }
        }
    }
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // メッセージをクリア
    $("#divShiwakeConfigLayer1ListMessage").html("");
    $("#divShiwakeConfigLayer1ListMessageBlock").hide();
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定編集レイヤload
    $("#divShiwakeConfigLayerEdit").html("");
    $("#divShiwakeConfigLayerEdit").load(
        "../tsf230/shiwakeConfig_loadLayer2Edit.asp",
        {
            intMethod       : xMethod,
            lngTenpoCode    : $("#hidShiwakeConfigLayer1List_TenpoCode").val(),
            intMeisaiKubun  : vMeisaiKubun,
            intDataSource   : vDataSource,
            lngSettingItem  : vSettingItem
        },
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status == "success") {
                switch ($("#hidShiwakeConfigLayer2Edit_ResultCode").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                    //設定編集レイヤ表示
                    if (xMethod === P_CON_METHOD_CREATE) {
                        asOnChangeMeisaiKubun();
                    } else {
                        asOnChangeDebitTaxKubun();
                        asOnChangeCreditTaxKubun();
                    }
                    cfOpenPopupAtLevel("divShiwakeConfigLayerEdit", 2);
                    $("#divShiwakeConfigLayerEdit input, #divShiwakeConfigLayerEdit select").change(function() {
                        requireConfirm2 = true;
                    });
                    break;
                default:
                    //エラー
                    $("#divShiwakeConfigLayer1ListMessage").html("<%= MSG_ERR001%>");
                    $("#divShiwakeConfigLayer1ListMessageBlock").show();
                    break;
                }
            } else {
                //エラー
                $("#divShiwakeConfigLayer1ListMessage").html("<%= MSG_ERR001%>");
                $("#divShiwakeConfigLayer1ListMessageBlock").show();
                if (window.console) {
                    window.console.log(text);
                }
            }
            //待ち合わせ画像を非表示化
            afAjaxWaitHide();
        }
    );
}

/**
 * 項目説明の開閉処理
 */
function toggleDescription() {
    if ($("#divShiwakeConfigLayer2EditDescriptionContent").toggle().is(":visible")) {
        $("#btnShiwakeConfigLayer2EditDescription").val("項目説明閉じる");
    } else {
        $("#btnShiwakeConfigLayer2EditDescription").val("項目説明");
    }
}

/**
 * 設定編集レイヤ(明細)の「明細区分」変更時の処理
 */
function asOnChangeMeisaiKubun() {
    var xMeisaiKubun = $("#selShiwakeConfigLayer2Edit_MeisaiKubun").val() - 0;
    //金券、クーポン釣有無の取得先＆設定項目
    $("#tdShiwakeConfigLayer2Edit_SettingItem .setting-item").hide();
    if (xMeisaiKubun === 3 || xMeisaiKubun === 4 || xMeisaiKubun === 5) {
        $("#tdShiwakeConfigLayer2Edit_DataSource input[name='rdoDataSource']").prop("disabled", false);
        asOnChangeDataSource();
    } else {
        $("#tdShiwakeConfigLayer2Edit_DataSource input[name='rdoDataSource']").prop("disabled", true);
        if (xMeisaiKubun === 9) {
            $("#spanShiwakeConfigLayer2Edit_SettingItem9").show();
        } else {
            $("#selShiwakeConfigLayer2Edit_SettingItem" + xMeisaiKubun).show();
        }
    }
    //借方 科目
    $("#selShiwakeConfigLayer2Edit_DebitKamoku,#spanShiwakeConfigLayer2Edit_DebitKamoku").hide();
    if (xMeisaiKubun === 8) {
        asOnChangeSettingItem8()
        $("#spanShiwakeConfigLayer2Edit_DebitKamoku").show();
    } else {
        $("#selShiwakeConfigLayer2Edit_DebitKamoku").show();
    }
    //借方 課区
    $("#selShiwakeConfigLayer2Edit_DebitKaku").prop("disabled", xMeisaiKubun !== 8);
    //借方 税区分
    $("#selShiwakeConfigLayer2Edit_DebitTaxKubun").prop("disabled", xMeisaiKubun !== 8);
    asOnChangeDebitTaxKubun();
    //貸方 課区
    $("#selShiwakeConfigLayer2Edit_CreditKaku").prop("disabled", xMeisaiKubun !== 8);
    //貸方 税区分
    $("#selShiwakeConfigLayer2Edit_CreditTaxKubun").prop("disabled", xMeisaiKubun !== 8);
    asOnChangeCreditTaxKubun();
}

/**
 * 設定編集レイヤ(明細)の「金券、クーポン釣有無の取得先」変更時の処理
 */
function asOnChangeDataSource() {
    var xMeisaiKubun = $("#selShiwakeConfigLayer2Edit_MeisaiKubun").val() - 0;
    var xDataSource = $("#tdShiwakeConfigLayer2Edit_DataSource input[name='rdoDataSource']:checked").val() - 0;
    //設定項目
    $("#tdShiwakeConfigLayer2Edit_SettingItem .setting-item").hide();
    if (xDataSource === 1) {
        $("#selShiwakeConfigLayer2Edit_SettingItem" + (xMeisaiKubun + 7)).show();
    } else {
        $("#selShiwakeConfigLayer2Edit_SettingItem" + xMeisaiKubun).show();
    }
}

/**
 * 設定編集レイヤ(明細)の「選択項目（小口現金科目）」変更時の処理
 */
function asOnChangeSettingItem8() {
    $("#spanShiwakeConfigLayer2Edit_DebitKamoku").text($("#selShiwakeConfigLayer2Edit_SettingItem8 option:selected").text());
}

/**
 * 設定編集レイヤ(明細)の「借方 補助科目」変更時の処理
 */
function asOnChangeDebitSubKamoku() {
    var xDebitSubKamoku = $("#selShiwakeConfigLayer2Edit_DebitSubKamoku").val() - 0;
    if (xDebitSubKamoku === 1 || xDebitSubKamoku === 3) {
        $("#txtShiwakeConfigLayer2Edit_DebitSubKamokuText").prop("disabled", false);
    } else {
        $("#txtShiwakeConfigLayer2Edit_DebitSubKamokuText").prop("disabled", true);
    }
}

/**
 * 設定編集レイヤ(明細)の「貸方 補助科目」変更時の処理
 */
function asOnChangeCreditSubKamoku() {
    var xCreditSubKamoku = $("#selShiwakeConfigLayer2Edit_CreditSubKamoku").val() - 0;
    if (xCreditSubKamoku === 1 || xCreditSubKamoku === 3) {
        $("#txtShiwakeConfigLayer2Edit_CreditSubKamokuText").prop("disabled", false);
    } else {
        $("#txtShiwakeConfigLayer2Edit_CreditSubKamokuText").prop("disabled", true);
    }
}

/**
 * 設定編集レイヤ(明細)の「借方 税区分」変更時の処理
 */
function asOnChangeDebitTaxKubun() {
    var xMethod = $("#hidShiwakeConfigLayer2Edit_Method").val() - 0;
    var xMeisaiKubun = $((xMethod === P_CON_METHOD_CREATE) ? "#selShiwakeConfigLayer2Edit_MeisaiKubun" : "#hidShiwakeConfigLayer2Edit_MeisaiKubun").val() - 0;
    var $taxKubun = $("#selShiwakeConfigLayer2Edit_DebitTaxKubun");
    var $taxKubunName = $("#txtShiwakeConfigLayer2Edit_DebitTaxKubunName");
    $taxKubunName.prop("disabled", xMeisaiKubun !== 8 || $taxKubun.val() === "0");
    if ($taxKubunName.val() == "" || $taxKubunName.val() == $taxKubunName.data("name")) {
        var xName = $taxKubun.find("option:selected").data("name");
        $taxKubunName.val(xName);
        $taxKubunName.data("name", xName);
    }
}

/**
 * 設定編集レイヤ(明細)の「貸方 税区分」変更時の処理
 */
function asOnChangeCreditTaxKubun() {
    var xMethod = $("#hidShiwakeConfigLayer2Edit_Method").val() - 0;
    var xMeisaiKubun = $((xMethod === P_CON_METHOD_CREATE) ? "#selShiwakeConfigLayer2Edit_MeisaiKubun" : "#hidShiwakeConfigLayer2Edit_MeisaiKubun").val() - 0;
    var $taxKubun = $("#selShiwakeConfigLayer2Edit_CreditTaxKubun");
    var $taxKubunName = $("#txtShiwakeConfigLayer2Edit_CreditTaxKubunName");
    $taxKubunName.prop("disabled", xMeisaiKubun !== 8 || $taxKubun.val() === "0");
    if ($taxKubunName.val() == "" || $taxKubunName.val() == $taxKubunName.data("name")) {
        var xName = $taxKubun.find("option:selected").data("name");
        $taxKubunName.val(xName);
        $taxKubunName.data("name", xName);
    }
}

/**
 * 設定編集レイヤ(明細)の保存ボタン押下時の処理
 */
function onClickShiwakeConfig_MeisaiSave() {
    var xMethod = $("#hidShiwakeConfigLayer2Edit_Method").val() - 0;
    var xSaveMethod = xMethod === P_CON_METHOD_CREATE ? P_CON_METHOD_INSERT : P_CON_METHOD_UPDATE;
    var xTenpoCode = $("#hidShiwakeConfigLayer2Edit_TenpoCode").val() - 0;
    var $obj;
    //明細区分，金券、クーポン釣有無の取得先，設定項目
    var xMeisaiKubun, xDataSource, xSettingItem;
    if (xMethod === P_CON_METHOD_CREATE) {
        var $meisaiKubun = $("#selShiwakeConfigLayer2Edit_MeisaiKubun");
        xMeisaiKubun = $meisaiKubun.val() - 0;
        xDataSource = $("#tdShiwakeConfigLayer2Edit_DataSource input[name='rdoDataSource']:checked").val() - 0;
        if (xMeisaiKubun === 9) {
            xSettingItem = 0;
        } else {
            if ((xMeisaiKubun === 3 || xMeisaiKubun === 4 || xMeisaiKubun === 5) && xDataSource === 1) {
                $obj = $("#selShiwakeConfigLayer2Edit_SettingItem" + (xMeisaiKubun + 7));
            } else {
                $obj = $("#selShiwakeConfigLayer2Edit_SettingItem" + xMeisaiKubun);
            }
            if ($obj.children().length == 0) {
                alert("設定項目が未選択です。明細区分を選びなおしてください。");
                csFocus($meisaiKubun);
                return;
            }
            xSettingItem = $obj.val() - 0;
        }
    } else {
        xMeisaiKubun = $("#hidShiwakeConfigLayer2Edit_MeisaiKubun").val() - 0;
        xDataSource = $("#hidShiwakeConfigLayer2Edit_DataSource").val() - 0;
        xSettingItem = $("#hidShiwakeConfigLayer2Edit_SettingItem").val() - 0;
    }
    //売上データの出力，諸口コード
    var xOutputType, xShokuchiCode;
    xOutputType = $("#tblShiwakeConfigLayer1ListHeader input[name='rdoOutputType']:checked").val() - 0;
    if (xOutputType === P_CON_OUTPUT_TYPE_SINGLE) {
        xShokuchiCode = $("#txtShiwakeConfigLayer1ListShokuchiCode").val() - 0;
    } else {
        xShokuchiCode = 0;
    }
    //借方項目（科目CD，補助科目，補助科目自由入力，部門，課区，税区分，税区分名称）
    var xDebitKamokuCode, xDebitSubKamoku, xDebitSubKamokuText, xDebitBumon, xDebitKaku, xDebitTaxKubun, xDebitTaxKubunName;
    if (xMeisaiKubun === 8) {
        xDebitKamokuCode = xSettingItem;
    } else {
        xDebitKamokuCode = $("#selShiwakeConfigLayer2Edit_DebitKamoku").val() - 0;
    }
    xDebitSubKamoku = $("#selShiwakeConfigLayer2Edit_DebitSubKamoku").val() - 0;
    if (xDebitSubKamoku === 1 || xDebitSubKamoku === 3) {
        //補助科目自由入力：禁則チェック、カンマチェック、全角20文字チェック
        $obj = $("#txtShiwakeConfigLayer2Edit_DebitSubKamokuText");
        cfValidateSQL_jQueryObj($obj);
        cfValidateComma_jQueryObj($obj);
        if (!cfValidateZenkakuLength_jQueryObj($obj, 40, "補助科目自由入力")) {
            return;
        }
        xDebitSubKamokuText = $obj.val();
    } else {
        xDebitSubKamokuText = "";
    }
    xDebitBumon = $("#selShiwakeConfigLayer2Edit_DebitBumon").val() - 0;
    if (xMeisaiKubun === 8) {
        xDebitKaku = $("#selShiwakeConfigLayer2Edit_DebitKaku").val() - 0;
        xDebitTaxKubun = $("#selShiwakeConfigLayer2Edit_DebitTaxKubun").val() - 0;
        if (xDebitTaxKubun === 0) {
            xDebitTaxKubunName = "";
        } else {
            //税区分名称：禁則チェック、カンマチェック、必須チェック、全角10文字チェック
            $obj = $("#txtShiwakeConfigLayer2Edit_DebitTaxKubunName");
            cfValidateSQL_jQueryObj($obj);
            cfValidateComma_jQueryObj($obj);
            if (!cfValidateIsBlank_jQueryObj($obj, "税区分名称")) {
                return;
            }
            if (!cfValidateZenkakuLength_jQueryObj($obj, 20, "税区分名称")) {
                return;
            }
            xDebitTaxKubunName = $obj.val();
        }
    } else {
        xDebitKaku = 0;
        xDebitTaxKubun = 0;
        xDebitTaxKubunName = "";
    }
    //貸方項目（科目CD，補助科目，補助科目自由入力，部門，課区，税区分，税区分名称）
    var xCreditKamokuCode, xCreditSubKamoku, xCreditSubKamokuText, xCreditBumon, xCreditKaku, xCreditTaxKubun, xCreditTaxKubunName;
    xCreditKamokuCode = $("#selShiwakeConfigLayer2Edit_CreditKamoku").val() - 0;
    xCreditSubKamoku = $("#selShiwakeConfigLayer2Edit_CreditSubKamoku").val() - 0;
    if (xCreditSubKamoku === 1 || xCreditSubKamoku === 3) {
        //補助科目自由入力：禁則チェック、カンマチェック、全角20文字チェック
        $obj = $("#txtShiwakeConfigLayer2Edit_CreditSubKamokuText");
        cfValidateSQL_jQueryObj($obj);
        cfValidateComma_jQueryObj($obj);
        if (!cfValidateZenkakuLength_jQueryObj($obj, 40, "補助科目自由入力")) {
            return;
        }
        xCreditSubKamokuText = $obj.val();
    } else {
        xCreditSubKamokuText = "";
    }
    xCreditBumon = $("#selShiwakeConfigLayer2Edit_CreditBumon").val() - 0;
    if (xMeisaiKubun === 8) {
        xCreditKaku = $("#selShiwakeConfigLayer2Edit_CreditKaku").val() - 0;
        xCreditTaxKubun = $("#selShiwakeConfigLayer2Edit_CreditTaxKubun").val() - 0;
        if (xCreditTaxKubun === 0) {
            xCreditTaxKubunName = "";
        } else {
            //税区分名称：禁則チェック、カンマチェック、必須チェック、全角10文字チェック
            $obj = $("#txtShiwakeConfigLayer2Edit_CreditTaxKubunName");
            cfValidateSQL_jQueryObj($obj);
            cfValidateComma_jQueryObj($obj);
            if (!cfValidateIsBlank_jQueryObj($obj, "税区分名称")) {
                return;
            }
            if (!cfValidateZenkakuLength_jQueryObj($obj, 20, "税区分名称")) {
                return;
            }
            xCreditTaxKubunName = $obj.val();
        }
    } else {
        xCreditKaku = 0;
        xCreditTaxKubun = 0;
        xCreditTaxKubunName = "";
    }
    //日本語文字列は「afAjaxSearch_EscapeSJIS」でエスケープ
    var xData = {
        intMethod       : xSaveMethod,
        lngTenpoCode    : xTenpoCode,
        intMeisaiKubun  : xMeisaiKubun,
        intDataSource   : xDataSource,
        lngSettingItem  : xSettingItem,
        intOutputType   : xOutputType,
        lngShokuchiCode : xShokuchiCode,
        lngDebitKamokuCode    : xDebitKamokuCode,
        intDebitSubKamoku     : xDebitSubKamoku,
        strDebitSubKamokuText : afAjaxSearch_EscapeSJIS(xDebitSubKamokuText),
        intDebitBumon         : xDebitBumon,
        lngDebitKaku          : xDebitKaku,
        intDebitTaxKubun      : xDebitTaxKubun,
        strDebitTaxKubunName  : afAjaxSearch_EscapeSJIS(xDebitTaxKubunName),
        lngCreditKamokuCode    : xCreditKamokuCode,
        intCreditSubKamoku     : xCreditSubKamoku,
        strCreditSubKamokuText : afAjaxSearch_EscapeSJIS(xCreditSubKamokuText),
        intCreditBumon         : xCreditBumon,
        lngCreditKaku          : xCreditKaku,
        intCreditTaxKubun      : xCreditTaxKubun,
        strCreditTaxKubunName  : afAjaxSearch_EscapeSJIS(xCreditTaxKubunName)
    };
    window.console.log("onClickShiwakeConfig_MeisaiSave()", xData);
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // メッセージをクリア
    $("#divShiwakeConfigLayer2EditMessage").html("");
    $("#divShiwakeConfigLayer2EditMessageBlock").hide();
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定編集レイヤload
    $("#divShiwakeConfigLayerEdit").load(
        "../tsf230/shiwakeConfig_loadLayer2Edit.asp",
        xData,
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status !== "success") {
                //エラー
                $("#divShiwakeConfigLayer2EditMessage").html("<%= MSG_ERR001%>");
                $("#divShiwakeConfigLayer2EditMessageBlock").show();
                $("#divShiwakeConfigLayer2EditGridContainer").html("");
                if (window.console) {
                    window.console.log(text);
                }
            }
            if ($("#hidShiwakeConfigLayer2Edit_ResultCode").val() == <%=G_CON_RESULT_CODE_SUCCESSFUL%> && $("#hidShiwakeConfigLayer2Edit_Method").val() == xSaveMethod) {
                requireConfirm2 = false;
                asReDisplay_MeisaiSearch();
                asLoadLayerList(xTenpoCode, true);
            } else {
                //待ち合わせ画像を非表示化
                afAjaxWaitHide();
            }
        }
    );
}

/**
 * 複写登録ボタン押下処理
 */
function onClickShiwakeConfig_Copy() {
    var xTenpoCode = $("#hidShiwakeConfigLayer1List_TenpoCode").val() - 0;
    var xKitenDay = $("#idSelect_Common_KitenDay").val();
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // メッセージをクリア
    $("#divShiwakeConfigLayer1ListMessage").html("");
    $("#divShiwakeConfigLayer1ListMessageBlock").hide();
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定複写レイヤload
    $("#divShiwakeConfigLayerCopy").html("");
    $("#divShiwakeConfigLayerCopy").load(
        "../tsf230/shiwakeConfig_loadLayer2Copy.asp",
        {
            intMethod    : P_CON_METHOD_SHOW,
            lngTenpoCode : xTenpoCode,
            strKitenDay  : xKitenDay
        },
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status == "success") {
                switch ($("#hidShiwakeConfigLayer2Copy_ResultCode").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                    //設定複写レイヤ表示
                    cfOpenPopupAtLevel("divShiwakeConfigLayerCopy", 2);
                    $("#divShiwakeConfigLayerCopy select").change(function() {
                        requireConfirm2 = true;
                    });
                    break;
                default:
                    //エラー
                    $("#divShiwakeConfigLayer1ListMessage").html("<%= MSG_ERR001%>");
                    $("#divShiwakeConfigLayer1ListMessageBlock").show();
                    break;
                }
            } else {
                //エラー
                $("#divShiwakeConfigLayer1ListMessage").html("<%= MSG_ERR001%>");
                $("#divShiwakeConfigLayer1ListMessageBlock").show();
                if (window.console) {
                    window.console.log(text);
                }
            }
            //待ち合わせ画像を非表示化
            afAjaxWaitHide();
        }
    );
}

/**
 * 複写の保存ボタン押下時の処理
 */
function onClickShiwakeConfig_CopySave() {
    var xTenpoCode = $("#hidShiwakeConfigLayer1List_TenpoCode").val() - 0;
    var xKitenDay = $("#idSelect_Common_KitenDay").val();
    var xCopyToCode = $("#selShiwakeConfigLayer2Copy_CopyTo").val() - 0;
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // メッセージをクリア
    $("#divShiwakeConfigLayer2CopyMessage").html("");
    $("#divShiwakeConfigLayer2CopyMessageBlock").hide();
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定複写レイヤload
    $("#divShiwakeConfigLayerCopy").load(
        "../tsf230/shiwakeConfig_loadLayer2Copy.asp",
        {
            intMethod     : P_CON_METHOD_INSERT,
            lngTenpoCode  : xTenpoCode,
            strKitenDay   : xKitenDay,
            lngCopyToCode : xCopyToCode
        },
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status == "success") {
                requireConfirm2 = false;
                if ($("#hidShiwakeConfigLayer2Copy_ResultCode").val() == <%=G_CON_RESULT_CODE_SUCCESSFUL%> && $("#hidShiwakeConfigLayer2Copy_Method").val() == P_CON_METHOD_INSERT) {
                    asReDisplay_MeisaiSearch();
                } else {
                    //待ち合わせ画像を非表示化
                    afAjaxWaitHide();
                }
            } else {
                //エラー
                $("#divShiwakeConfigLayer2CopyMessage").html("<%= MSG_ERR001%>");
                $("#divShiwakeConfigLayer2CopyMessageBlock").show();
                $("#divShiwakeConfigLayer2CopyContainer,#divShiwakeConfigLayer2CopyButton").html("");
                if (window.console) {
                    window.console.log(text);
                }
                //待ち合わせ画像を非表示化
                afAjaxWaitHide();
            }
        }
    );
}
<%
End Sub
%>
