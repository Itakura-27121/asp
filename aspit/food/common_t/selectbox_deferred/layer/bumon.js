/************************************************************************
 *  ファイル名  : bumon.js
 *  機能概要    : selectbox_deferred用の部門検索レイヤ共通処理関数群
 *  備考        : このファイルの修正時はvbs_html.aspのcsIncludeCommonJavascriptHtmlHeaderを更新すること！！
 *              : ファイルはPHP版JavaScriptからの移植のため、コメントはJSDocで記載のまま。
 *  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 ************************************************************************/


/**
 * 部門検索レイヤ用の初期処理。
 *
 * @param vLayerLevel レイヤ階層値。１～３。
 * @param vSelector   セレクトボックスのセレクタ
 * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
 */
agSearchLayerDeferred_Initialize["bumon"] = function(vLayerLevel, vSelector) {
    //----- ローカル関数
    /**
     * 検索ボタン押下時の入力条件検証処理。
     *
     * @returns {boolean} 検証結果
     * @version Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
     */
    var xValidateFunction = function() {
        var $strCodeFrom    = $(searchBumonForm.strCodeFrom);
        var $strCodeTo      = $(searchBumonForm.strCodeTo);
        var $strName        = $(searchBumonForm.strName);
        //・コード(From)：半角変換・数値チェック
        cfConvertToHankaku_jQueryObj($strCodeFrom);
        if (!cfValidateIsCode_jQueryObj($strCodeFrom, 1, "コード")) {
            csConsoleLog("コード(From)：cfValidateIsCode_jQueryObj", "xValidateFunction(bumon)");
            return false;
        }
        //・コード(To)  ：半角変換・数値チェック
        cfConvertToHankaku_jQueryObj($strCodeTo);
        if (!cfValidateIsCode_jQueryObj($strCodeTo, 1, "コード")) {
            csConsoleLog("コード(To)：cfValidateIsCode_jQueryObj", "xValidateFunction(bumon)");
            return false;
        }
        //・コード(From-To)：大小比較チェック
        if (!cfValidateNumCompare_jQueryObj($strCodeFrom, $strCodeTo, "コード")) {
            csConsoleLog("コード(From-To)：cfValidateNumCompare_jQueryObj", "xValidateFunction(bumon)");
            return false;
        }
        //・名称：禁則チェック・全角文字数チェック(20) ※M_部門.部門名称は「varchar(50)」だが、gmf070\meisai.aspによると「NAME_MAXLENGTH=20」
        cfValidateSQL_jQueryObj($strName);
        if (!cfValidateZenkakuLength_jQueryObj($strName, 20, "名称")) {
            csConsoleLog("名称：cfValidateZenkakuLength_jQueryObj", "xValidateFunction(bumon)");
            return false;
        }
        return true;
    };

    //標準初期処理関数を呼ぶ
    //  {"type"                 : セレクトボックスの種類（"chiku", "gyotai", "bumon"など、詳細はファイル先頭部の説明を参照）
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
         "type"                 : "bumon"
        ,"layerLevel"           : vLayerLevel
        ,"selectorOfSelectbox"  : vSelector
        ,"selectorOfLayer"      : "#divSearchBumonLayer"
        ,"selectorOfSearch"     : "#img_button_SearchBumonSearch"
        ,"selectorOfClear"      : "#img_button_SearchBumonClear"
        ,"selectorOfMeisai"     : "#divSearchBumonLayerMeisai"
        ,"selectorOfSearchForm" : "#searchBumonForm"
        ,"selectorOfMeisaiForm" : "#searchBumonMeisaiForm"
        ,"validateFunction"     : xValidateFunction
    });
};
