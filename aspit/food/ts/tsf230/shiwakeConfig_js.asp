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

//初期実行
$(function() {
    var intDisplayCount = csLoadCookie("DisplayCount", 10);
    $("#intDisplayCount").val(intDisplayCount);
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
    var xExistsFilter = $("#hidShiwakeConfig_TenpoList").val();
    var xKitenDay = $("#idSelect_Common_KitenDay").val();
    var xRcdNumber;
    var xPageHoukou;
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
 */
function asLoadLayerList(vTenpoCode) {
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定一覧レイヤload
    $("#divShiwakeConfigLayerList").html("");
    $("#divShiwakeConfigLayerList").load(
        "../tsf230/shiwakeConfig_loadLayer1List.asp",
        {
            lngTenpoCode : vTenpoCode
        },
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status == "success") {
                asToggleDivKensaku(false);
                //設定一覧レイヤ表示
                cfOpenPopupAtLevel("divShiwakeConfigLayerList", 1);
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
 * 複写登録ボタン押下処理
 */
function onClickShiwakeConfig_Copy() {
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定編集レイヤload
    $("#divShiwakeConfigLayerCopy").html("");
    $("#divShiwakeConfigLayerCopy").load(
        "../tsf230/shiwakeConfig_loadLayerCopy.asp",
        {
            lngTenpoCode : 0
        },
        function(text, status) {
            //セッション切れチェック
            if (!csSessionCheck_Ajax(text)) {
                return;
            }
            if (status == "success") {
                //設定編集レイヤ表示
                cfOpenPopupAtLevel("divShiwakeConfigLayerCopy", 2);
            } else {
                //エラー
                afShowMessage("<%= MSG_ERR001%>");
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
    alert("設定一覧レイヤの保存ボタン押下");
}

/**
 * 売上・小口現金仕訳設定 設定編集レイヤの読み込み処理
 *
 * @param {number} vRowNumber   明細区分
 * @param {number} vDataSource  金券クーポン釣有無の取得先
 * @param {number} vSettingItem 設定項目CD
 */
function asLoadLayerEdit(vMeisaiKubun, vDataSource, vSettingItem) {
    // ajax設定
    $.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // 待ち合わせ画像を表示
    afAjaxWaitShow();
    // 設定編集レイヤload
    $("#divShiwakeConfigLayerEdit").html("");
    $("#divShiwakeConfigLayerEdit").load(
        "../tsf230/shiwakeConfig_loadLayer2Edit.asp",
        {
            intMethod       : vMeisaiKubun === 0 ? 0 : 1,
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
                //設定編集レイヤ表示
                cfOpenPopupAtLevel("divShiwakeConfigLayerEdit", 2);
            } else {
                //エラー
                afShowMessage("<%= MSG_ERR001%>");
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
        $("#rdoShiwakeConfigLayer2Edit_DataSource input[name='rdoDataSource']").prop("disabled", true);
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
    //借方 税区分名称
    $("#txtShiwakeConfigLayer2Edit_DebitTaxKubunName").prop("disabled", xMeisaiKubun !== 8);
    //貸方 課区
    $("#selShiwakeConfigLayer2Edit_CreditKaku").prop("disabled", xMeisaiKubun !== 8);
    //貸方 税区分
    $("#selShiwakeConfigLayer2Edit_CreditTaxKubun").prop("disabled", xMeisaiKubun !== 8);
    //貸方 税区分名称
    $("#txtShiwakeConfigLayer2Edit_CreditTaxKubunName").prop("disabled", xMeisaiKubun !== 8);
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
        $("#selShiwakeConfigLayer2Edit_SettingItem0").show();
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
 * 設定編集レイヤ(明細)の保存ボタン押下時の処理
 */
function onClickShiwakeConfig_MeisaiSave() {
    alert("明細の保存ボタン押下");
}

/**
 * 複写の保存ボタン押下時の処理
 */
function onClickShiwakeConfig_CopySave() {
    alert("複写の保存ボタン押下");
}
<%
End Sub
%>
