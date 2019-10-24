<!-- BankSearch_js.asp -->
<%
'************************************************************************
'*  ファイル名  : BankSearch_js.asp
'*  機能概要    : 銀行検索レイヤ用Javascript関数定義
'*  備考        : ★★★ 注意事項 ★★★
'*              : ドキュメントモード「Edge」を前提とする
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************

'************************************************************************
'*  関数名      : Sub csIncludeJavaScript_BankSearch()
'*  機能概要    : 銀行検索レイヤ用のJavascript関数定義
'*  引数        : 無し
'*  備考        : 呼び出し方はdescription.aspを参照。
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
Sub csIncludeJavaScript_BankSearch()
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'銀行検索レイヤ用オブジェクト'%>
var agBankSearch = {};

<%' HTMLのロード後処理 '%>
$(function(){
    <%' セレクトボックス・検索レイヤ用のJavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%' 検索ボタン押下時処理 '%>
    $("#idPopupLayer_btnSearch_BankSearch").on("click", function() {
        if (cfValidateInput_BankSearch()) {
            csExecuteSearch_BankSearch(0, 0);
        }
    });
    <%' クリアボタン押下時処理 '%>
    $("#idPopupLayer_btnClear_BankSearch").on("click", function() {
        frmBankSearch.reset();
    });
});
<%
'************************************************************************
'*  JS関数名    : csBindSelectBox_BankSearch
'*  機能概要    : セレクターと銀行検索レイヤと銀行セレクトの紐づけ処理
'*  引数        : vSelector   : 検索ボタンや検索用領域を指すjQuery用のセレクター
'*              : vBankSelect : 関数「cfInitializeBankSelect」戻り値のセレクトボックスオブジェクト
'*              : vLayerLevel : レイヤ階層値。1～3。
'*              : vLayerTop   : レイヤのTOP位置。省略可。
'*              : vLayerLeft  : レイヤのLEFT位置。省略可。
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function csBindSelectBox_BankSearch(vSelector, vBankSelect, vLayerLevel, vLayerTop, vLayerLeft) {
    $(document).on("click", vSelector, function() {
        csShowLayer_BankSearch(vBankSelect, vLayerLevel, vLayerTop, vLayerLeft);
    });
}
<%
'************************************************************************
'*  JS関数名    : csShowLayer_BankSearch
'*  機能概要    : 銀行検索レイヤの表示処理
'*  引数        : vBankSelect : 関数「cfInitializeBankSelect」戻り値のセレクトボックスオブジェクト
'*              : vLayerLevel : レイヤ階層値。1～3。
'*              : vLayerTop   : レイヤのTOP位置。省略可。
'*              : vLayerLeft  : レイヤのLEFT位置。省略可。
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function csShowLayer_BankSearch(vBankSelect, vLayerLevel, vLayerTop, vLayerLeft) {
    <%'パラメータチェック'%>
    if (!vBankSelect || !vBankSelect.strSelectId
                     || !isFinite(vBankSelect.lngFlagNoSelect)
                     || !isFinite(vBankSelect.lngValueType)) {
        alert("vBankSelectが不正です＝[" + vBankSelect + "]");
        return;
    }
    var $selectbox = $("#" + vBankSelect.strSelectId);
    if ($selectbox.size() == 0) {
        if (xSelectObj.blnDebugMode) {
            alert("デバッグモード警告：セレクトボックスが見つかりません＝[" + vBankSelect.strSelectId + "]");
        }
        return null;
    }
    if (!vLayerLevel || !isFinite(vLayerLevel) || vLayerLevel < 1 || vLayerLevel > 3) {
        if (vBankSelect.blnDebugMode) {
            alert("デバッグモード警告：vLayerLevelが不正です＝[" + vLayerLevel + "]");
        }
        return;
    }
    <%' 関数変数の初期化処理 '%>
    cfInitialze_Select_Common_Func();
    <%'レイヤ初期化処理'%>
    agBankSearch = {};
    agBankSearch.strSelectId     = vBankSelect.strSelectId;
    agBankSearch.lngFlagNoSelect = vBankSelect.lngFlagNoSelect;
    agBankSearch.lngValueType    = vBankSelect.lngValueType;
    agBankSearch.blnDebugMode    = vBankSelect.blnDebugMode ? true : false;
    agBankSearch.$selectbox      = $selectbox;
    agBankSearch.$option0        = $("#idOption0_" + agBankSearch.strSelectId);
    agBankSearch.blnMultipleFlg  = $selectbox.prop("multiple");
    agBankSearch.strSelectedVal  = agSelect_Common_Func_EscapeSJIS($selectbox.val() + "");
    agBankSearch.lngLayerLevel   = vLayerLevel;
    agBankSearch.lngDispMaxCnt;
    agBankSearch.strCodeFrom;
    agBankSearch.strCodeTo;
    agBankSearch.strName;
    frmBankSearch.reset();
    $("#idPopupLayer_divMeisai_BankSearch").html("");
    <%'閉じるボタンへの紐づけ処理'%>
    $("#idPopupLayer_btnClose_BankSearch").off("click");
    $("#idPopupLayer_btnClose_BankSearch").on("click", function(){cfClosePopupAtLevel(vLayerLevel)});
    <%'レイヤ表示処理'%>
    cfOpenPopupAtLevel("idPopupLayer_BankSearch", vLayerLevel, vLayerTop, vLayerLeft);
    
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateInput_BankSearch
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfValidateInput_BankSearch() {
    <%'コードFrom：半角変換・コードチェック・半角文字数チェック(4)・大小比較チェック '%>
    var $xObj = $("#idPopupLayer_txtCodeFrom_BankSearch");
    var $xObj2 = $("#idPopupLayer_txtCodeTo_BankSearch");
    cfConvertToHankaku_jQueryObj($xObj);
    if (!cfValidateIsCode_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
        return false;
    }
    cfConvertToHankaku_jQueryObj($xObj2);
    if (!cfValidateIsCode_jQueryObj($xObj2)) {
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
        return false;
    }
    if (!cfValidateNumCompare_jQueryObj($xObj, $xObj2)) {
        return false;
    }
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idPopupLayer_txtName_BankSearch");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : csExecuteSearch_BankSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
'*              : vRcdNumber  : 検索開始レコード位置
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function csExecuteSearch_BankSearch(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idPopupLayer_BankSearch image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agBankSearch.lngDispMaxCnt = $("#idPopupLayer_selDispMaxCnt_BankSearch").val();
        agBankSearch.strCodeFrom   = $("#idPopupLayer_txtCodeFrom_BankSearch").val();
        agBankSearch.strCodeTo     = $("#idPopupLayer_txtCodeTo_BankSearch").val();
        agBankSearch.strName       = agSelect_Common_Func_EscapeSJIS($("#idPopupLayer_txtName_BankSearch").val());
    }
    <%' Ajaxパラメータ '%>
    var xDataMap = {
         lngDispMaxCnt          : agBankSearch.lngDispMaxCnt
        ,lngFlgNoSelect         : agBankSearch.lngFlagNoSelect
        ,lngValueType           : agBankSearch.lngValueType
        ,strCodeFrom            : agBankSearch.strCodeFrom
        ,strCodeTo              : agBankSearch.strCodeTo
        ,strName                : agBankSearch.strName
        ,lngPageHoukou          : vPageHoukou
        ,lngRcdNumber           : vRcdNumber
        ,blnMultipleFlg         : agBankSearch.blnMultipleFlg
        ,strSelectedVal         : agBankSearch.strSelectedVal
        ,blnDebugMode           : agBankSearch.blnDebugMode
        ,intDefaultDBConnection : "<% = agintDefaultDBConnection %>"
    };
    <%' 待ち画像表示 '%>
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#idPopupLayer_divMeisai_BankSearch"
        ,name       : "agBankSearch.SearchExecute"
        ,url        : "../../common_t/selectbox_param/bank/BankSearch_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) {
            <%' コマンドボタンの使用不可解除 '%>
            $("#idPopupLayer_BankSearch image").prop("disabled", false);
            <%' 画面サイズを設定 '%>
            csSetPopupSize();
        }
        ,complete   : function(responseText, textStatus, jqXHR) {
            <%' 待ち画像非表示 '%>
            agSelect_Common_Func_AjaxWaitHide();
        }
    });
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_BankSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vValue    : セレクトボックス用のvalue値
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfOnClickLink_BankSearch(vIndex) {
    agBankSearch.$selectbox.val(vIndex);
    agBankSearch.$selectbox.trigger("change");
    cfClosePopupAtLevel(agBankSearch.lngLayerLevel);
}
<%
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_BankSearch
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_BankSearch(vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect(agBankSearch.$selectbox, agBankSearch.$option0, vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_BankSearch
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_BankSearch(vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect(agBankSearch.$selectbox, agBankSearch.$option0, vFlg, $("#idPopupLayer_tblMeisai_BankSearch").find("input.chk_BankSearch"));
}

//-->
</script>
<%
End Sub
%>
