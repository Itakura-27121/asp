/************************************************************************
 *  ファイル名  : shokuzai_daichu_bunrui.js
 *  機能概要    : selectbox_deferred用の食材大中分類検索レイヤ共通処理関数群
 *  備考        : このファイルの修正時はvbs_html.aspのcsIncludeCommonJavascriptHtmlHeaderを更新すること！！
 *              : ファイルはPHP版JavaScriptからの移植のため、コメントはJSDocで記載のまま。
 *  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 ************************************************************************/


/**
 * 食材大中分類検索レイヤ用の初期処理。
 *
 * @param vLayerLevel レイヤ階層値。１～３。
 * @param vSelector   セレクトボックスのセレクタ
 * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 */
agSearchLayerDeferred_Initialize["shokuzai_daichu_bunrui"] = function(vLayerLevel, vSelector) {
    //----- ローカル関数
    /**
     * 検索ボタン押下時の入力条件検証処理。
     *
     * @returns {boolean} 検証結果
     * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
     */
    var xValidateFunction = function() {
        var $strDaiCodeFrom = $(searchShokuzaiDaichuBunruiForm.strDaiCodeFrom);
        var $strDaiCodeTo   = $(searchShokuzaiDaichuBunruiForm.strDaiCodeTo);
        var $strChuCodeFrom = $(searchShokuzaiDaichuBunruiForm.strChuCodeFrom);
        var $strChuCodeTo   = $(searchShokuzaiDaichuBunruiForm.strChuCodeTo);
        var $strName        = $(searchShokuzaiDaichuBunruiForm.strName);
        //・大分類コード(From)：半角変換・数値チェック
        cfConvertToHankaku_jQueryObj($strDaiCodeFrom);
        if (!cfValidateIsCode_jQueryObj($strDaiCodeFrom, 1, "コード")) {
            csConsoleLog("コード(From)：cfValidateIsCode_jQueryObj", "xValidateFunction(shokuzai_daichu_bunrui)");
            return false;
        }
        //・大分類コード(To)  ：半角変換・数値チェック
        cfConvertToHankaku_jQueryObj($strDaiCodeTo);
        if (!cfValidateIsCode_jQueryObj($strDaiCodeTo, 1, "コード")) {
            csConsoleLog("コード(To)：cfValidateIsCode_jQueryObj", "xValidateFunction(shokuzai_daichu_bunrui)");
            return false;
        }
        //・大分類コード(From-To)：大小比較チェック
        if (!cfValidateNumCompare_jQueryObj($strDaiCodeFrom, $strDaiCodeTo, "コード")) {
            csConsoleLog("コード(From-To)：cfValidateNumCompare_jQueryObj", "xValidateFunction(shokuzai_daichu_bunrui)");
            return false;
        }
        //・中分類コード(From)：半角変換・数値チェック
        cfConvertToHankaku_jQueryObj($strChuCodeFrom);
        if (!cfValidateIsCode_jQueryObj($strChuCodeFrom, 1, "コード")) {
            csConsoleLog("コード(From)：cfValidateIsCode_jQueryObj", "xValidateFunction(shokuzai_daichu_bunrui)");
            return false;
        }
        //・中分類コード(To)  ：半角変換・数値チェック
        cfConvertToHankaku_jQueryObj($strChuCodeTo);
        if (!cfValidateIsCode_jQueryObj($strChuCodeTo, 1, "コード")) {
            csConsoleLog("コード(To)：cfValidateIsCode_jQueryObj", "xValidateFunction(shokuzai_daichu_bunrui)");
            return false;
        }
        //・中分類コード(From-To)：大小比較チェック
        if (!cfValidateNumCompare_jQueryObj($strChuCodeFrom, $strChuCodeTo, "コード")) {
            csConsoleLog("コード(From-To)：cfValidateNumCompare_jQueryObj", "xValidateFunction(shokuzai_daichu_bunrui)");
            return false;
        }
        //・名称：禁則チェック・全角文字数チェック(30)
        cfValidateSQL_jQueryObj($strName);
        if (!cfValidateZenkakuLength_jQueryObj($strName, 30, "名称")) {
            csConsoleLog("名称：cfValidateZenkakuLength_jQueryObj", "xValidateFunction(shokuzai_daichu_bunrui)");
            return false;
        }
        return true;
    };

    //標準初期処理関数を呼ぶ
    //  {"type"                 : セレクトボックスの種類（"chiku", "gyotai", "tenpo"など、詳細はファイル先頭部の説明を参照）
    //  ,"layerLevel"           : レイヤ階層値。１～３。
    //  ,"selectorOfSelectbox"  : セレクトボックスのセレクタ
    //  ,"selectorOfLayer"      : レイヤ<div>のセレクタ
    //  ,"selectorOfSearch"     : 検索ボタンのセレクタ
    //  ,"selectorOfClear"      : クリアボタンのセレクタ
    //  ,"selectorOfMeisai"     : 明細部のセレクタ
    //  ,"selectorOfSearchForm" : 検索部のフォームのセレクタ
    //  ,"selectorOfMeisaiForm" : 明細部のフォームのセレクタ
    //  ,"validateFunction"     : 入力条件検証処理関数
    //  }
    csDefaultInitialize_ForSearchLayer({
         "type"                 : "shokuzai_daichu_bunrui"
        ,"layerLevel"           : vLayerLevel
        ,"selectorOfSelectbox"  : vSelector
        ,"selectorOfLayer"      : "#divSearchShokuzaiDaichuBunruiLayer"
        ,"selectorOfSearch"     : "#img_button_SearchShokuzaiDaichuBunruiSearch"
        ,"selectorOfClear"      : "#img_button_SearchShokuzaiDaichuBunruiClear"
        ,"selectorOfMeisai"     : "#divSearchShokuzaiDaichuBunruiLayerMeisai"
        ,"selectorOfSearchForm" : "#searchShokuzaiDaichuBunruiForm"
        ,"selectorOfMeisaiForm" : "#searchShokuzaiDaichuBunruiMeisaiForm"
        ,"validateFunction"     : xValidateFunction
    });
};
