/************************************************************************
 *  ファイル名  : js_selectbox_deferred.js
 *  機能概要    : selectbox_deferred用の共通処理関数群
 *  備考        : このファイルの修正時はinclude_js.aspを更新すること！！
 *              : ファイルはPHP版JavaScriptからの移植のため、コメントはJSDocで記載のまま。
 *  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 ************************************************************************/

//**************************************************************************
// ★★★ 使い方説明 ★★★


// 〇手順
// １．include_js.asp を INCLUDEする。
// ２．JS初期化のタイミングでinclude_js.aspの「csInclude_selectbox_deferred()」を呼び出す。
// ３．セレクトボックス用の抽出条件関数を用意する
// ４．「cfCreateSelectboxDeferred()」を呼び出して、セレクトボックス用のdeferredを初期化する。
// ５．セレクトボックス用のdeferred を 画面初期処理や、セレクトボックスのchangeイベントに紐づけ
// ６．検索レイヤ呼び出しイベントに「csOpenSearchLayer()」を紐づけ
// ※セレクトボックスの連動はtsf170のmeisai_js.aspを参照。


// 〇実装済みの「vType」について
// ・bumon                  ：部門
// ・chiku                  ：地区
// ・gyotai                 ：業態
// ・kamoku                 ：科目
// ・kigyo                  ：企業 ※セレクトボックスの未実装。検索レイヤ無し。
// ・shiiresaki             ：仕入先
// ・shokuzai_daichu_bunrui ：食材大中分類
// ・tenpo                  ：店舗


// 〇利用可能な「vValueKey」、「vTextKey」について
//   以下の３つは殆どの場合に標準として実装されている。
// ・"pkey" ：「vType」の主キー項目。主キーが複数項目からなる場合、0埋めして結合。
// ・"code" ：「vType」のメインのコード値。
// ・"name" ：「vType」の標準的に使われる名称。名称と略称がある場合、基本的には名称。
//
// ・bumon
//   →「vValueKey」は"pkey" or "code" or "codename"
//   →「vTextKey」は"name"
//   →"codename"は、『部門CD4桁0埋め+部門名称』。
//
// ・chiku
//   →「vValueKey」は"pkey" or "code"
//   →「vTextKey」は"name"
//
// ・gyotai
//   →「vValueKey」は"pkey" or "code"
//   →「vTextKey」は"name"
//
// ・kamoku
//   →「vValueKey」は"pkey" or "code"
//   →「vTextKey」は"name"
//
// ・kigyo
//   →「vValueKey」は"pkey" or "code"
//   →「vTextKey」は"name"
//
// ・shiiresaki
//   →「vValueKey」は"pkey" or "code"
//   →「vTextKey」は"name" or "name_with_code"
//   →"name_with_code"は、『(仕入先CD)仕入先略称』。
//
// ・shokuzai_daichu_bunrui
//   →「vValueKey」は"pkey" or "daichu"
//   →「vTextKey」は"name" or "name_daichu"
//   →"daichu"は、『大分類CD4桁0埋め+中分類CD4桁0埋め』。
//   →"name_daichu"は、『大分類名称　【中分類名称】』。
//
// ・tenpo
//   →「vValueKey」は"pkey" or "code" or "index"
//   →「vTextKey」は"name"
//   →"index"は、『店舗表示順』。他のセレクトボックスと連動がある場合、"pkey" や "code"を使用してはいけない。


// 〇「vCriteriaFactory」で指定するパラメータについて。
//   以下の３つは基本的に必須。他は「vType」毎に異なる。
// ・"lngFcMode"    ：FCMode(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
// ・"lngTenpoKubun"：表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
// ・"strBaseDate"  ：基点日
//
// ・bumon
//   →"lngKigyoCode"           ：選択企業CD(選択無し時0)
//   →"strTenpoIndex"          ：選択店舗表示順(カンマ区切り ※店舗に絞込みがある場合選択無しをそのまま渡さない事)
//   →"blnDistinct"            ：コード・名称による重複排除するか否か
//   →"strBumonBaseDate"       ：部門基点日
//
// ・chiku
//   →"lngKigyoCode"           ：選択企業CD(選択無し時0)
//
// ・gyotai
//   →"lngKigyoCode"           ：選択企業CD(選択無し時0)
//   →"blnHacchuBunruiDefined" ：発注分類定義済か否か
//
// ・kamoku
//   →"lngKigyoCode"           ：選択企業CD(選択無し時0)
//   →"strSummaryKubun"        ：集計区分（0:集計科目以外、1:集計科目 ※カンマ区切りで複数指定可・空文字は絞込無し）
//   →"strCostKubun"           ：経費区分（0:仕入、1:経費科目、2:原価科目 ※カンマ区切りで複数指定可・空文字は絞込無し）
//   →"strGyomuKubun"          ：表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用 ※カンマ区切りで複数指定可・空文字は絞込無し）
//
// ・kigyo
//   →"lngDataFilterKubun"     ：データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
//
// ・shiiresaki
//   →"lngKigyoCode"           ：選択企業CD(選択無し時0)
//   →"strTenpoIndex"          ：選択店舗表示順(カンマ区切り ※店舗に絞込みがある場合選択無しをそのまま渡さない事)
//   →"blnFilterOnlyKigyo"     ：店舗に依らず企業のみで絞り込むか否か
//   →"blnExcludeAutoKenpin"   ：自動検品区分＝１を除外するか否か（※自動検品が有効な仕入先は仕入伝票を作らせないため）
//   →"lngReferTorihikiSettei" ：取引設定参照区分(0:参照無し、1:[M_取引設定].[企業営業所設定区分] = 1で絞り込み)
//
// ・shokuzai_daichu_bunrui
//   →"lngKigyoCode"           ：選択企業CD(選択無し時0)
//
// ・tenpo
//   →"lngKigyoCode"           ：選択企業CD(選択無し時0)
//   →"strChikuPkey"           ：選択地区主キー(カンマ区切り)
//   →"strChikuCode"           ：選択地区CD(カンマ区切り)
//   →"strGyotaiPkey"          ：選択業態主キー(カンマ区切り)
//   →"strGyotaiCode"          ：選択業態CD(カンマ区切り)
//   →"blnHacchuBunruiDefined" ：発注分類定義済か否か
//   →"lngFilterTankaKubun"    ：絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)
//   →"lngKigyoDataFilterKubun"：企業データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）


// 〇『選択無し』の追加方法
//   「vPreData」に『[{"value" : "0", "text" : "選択無し"}]』を渡してください。
//
//**************************************************************************


var agSelectboxDeferred_Initialized = false;  //セレクトボックス初期化済みフラグ

var agSearchLayerDeferred_Func_AjaxWaitShow;  //処理待ち画像表示の関数
var agSearchLayerDeferred_Func_AjaxWaitHide;  //処理待ち画像非表示化の関数
var agSearchLayerDeferred_Func_EscapeSJIS;    //文字列エスケープの関数

var agSearchLayerDeferred_Initialize = {};    //検索レイヤの初期処理の関数

/**
 * 関数変数の初期化処理。
 *
 * common_js.asp の cfInitialze_Select_Common_Func()を移植
 *
 * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 */
function csInitializeFunction_SearchLayerDeferred() {
    if (agSearchLayerDeferred_Func_AjaxWaitShow == undefined) {
        if ($("#idSelect_Common_Func_AjaxWaitShow").size() != 0) {
            agSearchLayerDeferred_Func_AjaxWaitShow = eval($("#idSelect_Common_Func_AjaxWaitShow").val());
        } else {
            agSearchLayerDeferred_Func_AjaxWaitShow = eval("afAjaxWaitShow");
        }
    }
    if (agSearchLayerDeferred_Func_AjaxWaitHide == undefined) {
        if ($("#idSelect_Common_Func_AjaxWaitHide").size() != 0) {
            agSearchLayerDeferred_Func_AjaxWaitHide = eval($("#idSelect_Common_Func_AjaxWaitHide").val());
        } else {
            agSearchLayerDeferred_Func_AjaxWaitHide = eval("afAjaxWaitHide");
        }
    }
    if (agSearchLayerDeferred_Func_EscapeSJIS == undefined) {
        if ($("#idSelect_Common_Func_EscapeSJIS").size() != 0) {
            agSearchLayerDeferred_Func_EscapeSJIS = eval($("#idSelect_Common_Func_EscapeSJIS").val());
        } else {
            agSearchLayerDeferred_Func_EscapeSJIS = eval("afAjaxSearch_EscapeSJIS");
        }
    }
}

/**
 * セレクトボックス用のDeferredインタフェース作成処理。
 *
 * @param vType            セレクトボックスの種類（"kigyo", "chiku", "gyotai", "tenpo"など、詳細はファイル先頭部の説明を参照）
 * @param vSelector        セレクトボックスのセレクタ
 * @param vValueKey        <option>のvalue属性用の識別用キー（"pkey", "code"など、詳細はファイル先頭部の説明を参照）
 * @param vTextKey         <option>のテキスト用の識別用キー（"name"など、詳細はファイル先頭部の説明を参照）
 * @param vCriteriaFactory 'key:value'形式条件データの生成関数（"lngFcMode"、"lngTenpoKubun"、"strBaseDate"は必須）
 * @param vDefault         初期選択値。multipleの場合は配列とすること。agSelectboxDeferred_Initialized = trueの時は無効。
 * @param vKeepSelected    true指定時、セレクトボックスが子要素を持つ場合はvDefalutを無視し、可能な限り選択項目を引き継ぐ。
 * @param vPreData         先頭追加項目の指定。省略可。選択無しなどの指定用。
 * @param vPostData        末尾追加項目の指定。省略可。
 * @returns {*} セレクトボックス用のDeferredインタフェース
 * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 */
function cfCreateSelectboxDeferred(vType, vSelector, vValueKey, vTextKey, vCriteriaFactory, vDefault, vKeepSelected, vPreData, vPostData) {
    if (!vSelector) {
        return new Error("vSelector is not specified.");
    }
    var $selectbox = $(vSelector);
    var xName = "createSelectbox(" + vType + ")";
    return function () {
        var dfd = $.Deferred();
        var xData = vCriteriaFactory();
        var xDefault = (agSelectboxDeferred_Initialized ? [] : vDefault);
        if (vKeepSelected && $selectbox.children().length) {
            xDefault = $selectbox.val();
        }
        if (xDefault == null) {
            xDefault = [];
        }
        if (!$.isArray(xDefault)) {
            xDefault = [xDefault];
        }
        csAspitAjaxJSON({
            name    : xName,
            url     : "../../../food/common_t/selectbox_deferred/api/" + vType + ".asp",
            data    : xData,
            success : function (json, textStatus, jqXHR) {
                var xIdx;
                try {
                    //セレクトボックスの<option>を構築
                    $selectbox.empty();
                    if (vPreData && Array.isArray(vPreData)) {
                        for (xIdx = 0; xIdx < vPreData.length; xIdx++) {
                            $("<option>").attr("value", vPreData[xIdx].value).addClass("predata").text(vPreData[xIdx].text).appendTo($selectbox);
                        }
                    }
                    if (json.data && Array.isArray(json.data)) {
                        for (xIdx = 0; xIdx < json.data.length; xIdx++) {
                            $("<option>").attr("value", json.data[xIdx][vValueKey]).addClass("data").text(json.data[xIdx][vTextKey]).appendTo($selectbox);
                        }
                    }
                    if (vPostData && Array.isArray(vPostData)) {
                        for (xIdx = 0; xIdx < vPostData.length; xIdx++) {
                            $("<option>").attr("value", vPostData[xIdx].value).addClass("postdata").text(vPostData[xIdx].text).appendTo($selectbox);
                        }
                    }
                    for (var xIdx = 0; xIdx < xDefault.length; xIdx++) {
                        $selectbox.children("option[value=" + xDefault[xIdx] + "]").prop("selected", true);
                    }
                    if (!$selectbox.children("option:selected").length) {
                        $selectbox.children("option:first").prop("selected", true);
                    }
                    csConsoleLog(vSelector + "初期化", xName);
                    dfd.resolve();
                } catch (e) {
                    csConsoleLog(e, xName);
                    dfd.reject();
                }
            },
            error   : function (responseText, textStatus, jqXHR) {
                dfd.reject();
            }
        });
        return dfd.promise();
    };
}
/**
 * 抽出条件用のセレクトボックス選択値取得関数。
 *
 * @param $vSelect         セレクトボックスのjQueryオブジェクト。
 * @param vNoSelectValue   『選択無し』の値。省略時は"0"。
 * @param vNullValue       選択されている<option>なしを意味する値。省略時は"-1"。
 * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 */
function cfGetSelectValueForCriteria($vSelect, vNoSelectValue, vNullValue) {
    var undef;
    vNoSelectValue = (vNoSelectValue === undef) ? "0" : vNoSelectValue;
    vNullValue = (vNullValue === undef) ? "-1" : vNullValue;
    var xValue = $vSelect.val();
    if (xValue) {
        if (jQuery.inArray(vNoSelectValue, xValue) >= 0) {
            xValue = [];
            $vSelect.children("option[value!='" + vNoSelectValue + "']").each(function(){xValue.push(this.value)});
            if (xValue && xValue.length > 0) {
                xValue = xValue.join(",");
            } else {
                xValue = vNullValue;
            }
        } else {
            xValue = xValue.join(",");
        }
    } else {
        xValue = vNullValue;
    }
    return xValue;
}
/**
 * 検索レイヤ表示処理。
 *
 * @param vLayerLevel      レイヤ階層値。１～３。
 * @param vType            セレクトボックスの種類（"chiku", "gyotai", "tenpo"など、詳細はファイル先頭部の説明を参照）
 * @param vSelector        セレクトボックスのセレクタ
 * @param vValueKey        <option>のvalue属性用の識別用キー（"pkey", "code"など、詳細はファイル先頭部の説明を参照）
 * @param vTextKey         <option>のテキスト用の識別用キー（"name"など、詳細はファイル先頭部の説明を参照）
 * @param vCriteriaFactory 'key:value'形式条件データの生成関数（"lngFcMode"、"lngTenpoKubun"、"strBaseDate"は必須）
 * @param vLayerTop        レイヤのTOP位置。省略可。
 * @param vLayerLeft       レイヤのLEFT位置。省略可。
 * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 */
function csOpenSearchLayer(vLayerLevel, vType, vSelector, vValueKey, vTextKey, vCriteriaFactory, vLayerTop, vLayerLeft) {
    var $xLayerWrapper;
    switch (vLayerLevel - 0) {
        case 1:
            $xLayerWrapper = $("#divLayerWrapper1");
            break;
        case 2:
            $xLayerWrapper = $("#divLayerWrapper2");
            break;
        case 3:
            $xLayerWrapper = $("#divLayerWrapper3");
            break;
        default:
            aspit.log("vLayerLevelが不正です＝[" + vLayerLevel + "]", "csOpenSearchLayer");
            return;
    }
    var xData = vCriteriaFactory();
    xData["type"] = vType;
    xData["selector"] = vSelector;
    xData["valueKey"] = vValueKey;
    xData["textKey"] = vTextKey;
    xData["layerLevel"] = vLayerLevel;
    xData["multiple"] = $(vSelector).prop("multiple") ? 1 : 0;
    //処理待ち画像表示
    csInitializeFunction_SearchLayerDeferred();
    agSearchLayerDeferred_Func_AjaxWaitShow();
    //明細Div・レイヤラッパーをクリア
    $xLayerWrapper.empty();
    //Ajax呼び出し
    csAspitLoad({
        selector    : $xLayerWrapper.selector,
        name        : "csOpenSearchLayer(" + vType + ")",
        url         : "../../../food/common_t/selectbox_deferred/layer/" + vType + ".asp",
        data        : xData,
        success     : function (responseText, textStatus, jqXHR) {
            agSearchLayerDeferred_Initialize[vType](vLayerLevel, vSelector);
            cfOpenPopupAtLevel($xLayerWrapper.attr("id"), vLayerLevel, vLayerTop, vLayerLeft);
        },
        error       : function (responseText, textStatus, jqXHR) {
            //Ajaxエラー
            $("body").empty().append(responseText);
        },
        complete    : function (responseText, textStatus, jqXHR) {
            //処理待ち画像非表示化
            agSearchLayerDeferred_Func_AjaxWaitHide();
        }
    });
}

/**
 * 検索レイヤ用の標準的な初期処理。
 *
 * @param vParameters 以下の要素を持つパラメータオブジェクト。
 *      {"type"                 : セレクトボックスの種類（"chiku", "gyotai", "tenpo"など、詳細はファイル先頭部の説明を参照）
 *      ,"layerLevel"           : レイヤ階層値。１～３。
 *      ,"selectorOfSelectbox"  : セレクトボックスのセレクタ
 *      ,"selectorOfLayer"      : レイヤ<div>のセレクタ
 *      ,"selectorOfSearch"     : 検索ボタンのセレクタ
 *      ,"selectorOfClear"      : クリアボタンのセレクタ
 *      ,"selectorOfMeisai"     : 明細部のセレクタ
 *      ,"selectorOfSearchForm" : 検索部のフォームのセレクタ
 *      ,"selectorOfMeisaiForm" : 明細部のフォームのセレクタ
 *      ,"validateFunction"     : 入力条件検証処理関数
 *      }
 * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 */
function csDefaultInitialize_ForSearchLayer(vParameters) {
    //----- ローカル変数
    var $selectbox = $(vParameters.selectorOfSelectbox);
    var $divMeisai = $(vParameters.selectorOfMeisai);


    //----- ローカル関数
    /**
     * 指定されたセレクトボックスの現在の選択値を文字列で取得する。
     *
     * @param $selectbox <select>のjQueryオブジェクト
     * @return {string} $selectboxの現在の選択値（multipleの場合はカンマ区切り文字列）
     * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
     */
    var xGetCurrentSelected = function() {
        if ($selectbox.prop("multiple")) {
            var currentSelected = $selectbox.val();
            if (currentSelected) {
                return agSearchLayerDeferred_Func_EscapeSJIS(currentSelected.join(","));
            } else {
                return "";
            }
        } else {
            return "";
        }
    };

    /**
     * フォームデータ作成処理。
     *
     * @param vSelectorOfSearchForm <form>オブジェクトのセレクタ
     * @return {*} {key:value}形式のオブジェクト
     * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
     */
    var xCreateFormData = function(vSelectorOfSearchForm) {
        var xArray
            = $(vSelectorOfSearchForm).find("input[name],textarea[name],select[name]")
                .filter(function() {
                    if ($(this).is(":disabled")) {
                        return false;
                    }
                    if (this.type.toLowerCase() === "radio") {
                        if (!this.checked) {
                            return false;
                        }
                    }
                    return true;
                })
                .map(function() {
                    var val = $(this).val();
                    if (this.type.toLowerCase() === "checkbox") {
                        val = this.checked ? 1 : 0;
                    }
                    if (val == null) {
                        val = "";
                    } else {
                        if ($.isArray(val)) {
                            val = val_join(",");
                        } else {
                            val = agSearchLayerDeferred_Func_EscapeSJIS(val);
                        }
                    }
                    return {name: this.name, value: val};
                })
                .get();
        return _.reduce(xArray, function(memo, vObj) {memo[vObj.name] = vObj.value; return memo;}, {});
    }
    /**
     * 明細データ検索処理。
     *
     * @param vData 送信データ配列
     * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
     */
    var xSearchMeisai = function(vData) {
        //処理待ち画像表示
        csInitializeFunction_SearchLayerDeferred();
        agSearchLayerDeferred_Func_AjaxWaitShow();
        //明細部をクリア
        $divMeisai.empty();
        //Ajax呼び出し
        csAspitLoad({
            selector   : vParameters.selectorOfMeisai,
            name       : "xSearchMeisai(" + vParameters.type + ")",
            url        : "../../../food/common_t/selectbox_deferred/layer/" + vParameters.type + "Meisai.asp",
            data       : vData,
            success    : function(responseText, textStatus, jqXHR) {
                //明細表示
            },
            error      : function(responseText, textStatus, jqXHR) {
                //Ajaxエラー
                $("body").empty().append(responseText);
            },
            complete   : function(responseText, textStatus, jqXHR) {
                //処理待ち画像非表示化
                agSearchLayerDeferred_Func_AjaxWaitHide();
            }
        });
    };



    //----- イベントへの割り当て
    //・閉じるボタン押下時処理
    $(vParameters.selectorOfLayer + " img.img_layer_closer").on("click", function() {
        cfClosePopupAtLevel(vParameters.layerLevel);
    });

    //・クリアボタン押下時処理
    $(vParameters.selectorOfClear).on("click", function() {
        var $img_button = $(vParameters.selectorOfLayer + " img.img_button");
        $img_button.prop("disabled", true);
        var searchForm = $(vParameters.selectorOfSearchForm).get(0);
        searchForm.reset();
        $img_button.prop("disabled", false);
    });

    //・検索ボタン押下時処理
    $(vParameters.selectorOfSearch).on("click", function() {
        var $img_button = $(vParameters.selectorOfLayer + " img.img_button");
        $img_button.prop("disabled", true);
        if (vParameters.validateFunction()) {
            var xData = xCreateFormData(vParameters.selectorOfSearchForm);
            xData["currentSelected"] = xGetCurrentSelected();
            xSearchMeisai(xData);
        }
        $img_button.prop("disabled", false);
    });

    //・ページネーションイベント処理（先頭ページ・前ページ・次ページ・最終ページ）
    $divMeisai.on("click", "table.tbl_pagenator img", function() {
        var $img_button = $(vParameters.selectorOfLayer + " img.img_button");
        $img_button.prop("disabled", true);
        var xData = xCreateFormData(vParameters.selectorOfMeisaiForm);
        xData["currentSelected"] = xGetCurrentSelected();
        switch (this.name) {
        case "first":
            xData["lngPageHoukou"] = 2;
            xData["lngRcdNumber"] = xData["lngPageLimit"];
            break;
        case "prev":
            xData["lngPageHoukou"] = 2;
            break;
        case "next":
            xData["lngPageHoukou"] = 1;
            break;
        case "last":
            xData["lngPageHoukou"] = 2;
            xData["lngRcdNumber"] = (xData["lngPageLimit"] * xData["lngMaxPage"]);
            break;
        }
        xSearchMeisai(xData);
        $img_button.prop("disabled", false);
    });

    //・ページネーションイベント処理（指定ページ）
    $divMeisai.on("change", "select.sel_page", function() {
        var $img_button = $(vParameters.selectorOfLayer + " img.img_button");
        $img_button.prop("disabled", true);
        var xData = xCreateFormData(vParameters.selectorOfMeisaiForm);
        xData["currentSelected"] = xGetCurrentSelected();
        xData["lngPageHoukou"] = 2;
        xData["lngRcdNumber"] = (xData["lngPageLimit"] * xData["page"]);
        xSearchMeisai(xData);
        $img_button.prop("disabled", false);
    });

    if ($selectbox.prop("multiple")) {
        //・チェックボックス押下時処理
        $divMeisai.on("click", "input.checkbox", function() {
            var xValue = $(this).parent().parent().find("input.meisaiValue").val();
            var xCheck = this.checked;
            $selectbox.find("option[value='" + xValue + "']").prop("selected", xCheck);
            if ($selectbox.find("option.data:selected").length > 0) {
                $selectbox.find("option.predata").prop("selected", false);
            } else {
                $selectbox.find("option.predata").prop("selected", true);
            }
            $selectbox.trigger("change");
        });
        //・（ページ内）全選択・全選択解除押下時処理
        $divMeisai.on("click", "img.img_meisai_checkbox", function() {
            var xCheck = (this.name === "checkbox_on");
            $divMeisai.find("input.checkbox").prop("checked", xCheck);
            $divMeisai.find("input.meisaiValue").each(function(){
                $selectbox.find("option[value='" + this.value + "']").prop("selected", xCheck);
            });
            if ($selectbox.find("option.data:selected").length > 0) {
                $selectbox.find("option.predata").prop("selected", false);
            } else {
                $selectbox.find("option.predata").prop("selected", true);
            }
            //※レンダリング後にイベントを起動できるようにする
            setTimeout(function() { $selectbox.trigger("change")});
        });
    } else {
        //・リンク押下時処理
        $divMeisai.on("click", "span.forLinkText", function() {
            var xValue = $(this).parent().parent().find("input.meisaiValue").val();
            $selectbox.val(xValue).trigger("change");
            cfClosePopupAtLevel(vParameters.layerLevel);
        });
    }
}
