<!-- BankBranchSearch_js.asp -->
<%
'************************************************************************
'*  ファイル名  : BankBranchSearch_js.asp
'*  機能概要    : 銀行支店検索レイヤ用Javascript関数定義
'*  備考        : ★★★ 注意事項 ★★★
'*              : ドキュメントモード「Edge」を前提とする
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************

'************************************************************************
'*  関数名      : Sub csIncludeJavaScript_BankBranchSearch()
'*  機能概要    : 銀行支店検索レイヤ用のJavascript関数定義
'*  引数        : 無し
'*  備考        : 呼び出し方はdescription.aspを参照。
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
Sub csIncludeJavaScript_BankBranchSearch()
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'銀行支店検索レイヤ用オブジェクト'%>
var agBankBranchSearch = {};

<%' HTMLのロード後処理 '%>
$(function(){
    <%' セレクトボックス・検索レイヤ用のJavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%' 検索ボタン押下時処理 '%>
    $("#idPopupLayer_btnSearch_BankBranchSearch").on("click", function() {
        if (cfValidateInput_BankBranchSearch()) {
            csExecuteSearch_BankBranchSearch(0, 0);
        }
    });
    <%' クリアボタン押下時処理 '%>
    $("#idPopupLayer_btnClear_BankBranchSearch").on("click", function() {
        frmBankBranchSearch.reset();
    });
});
<%
'************************************************************************
'*  JS関数名    : csBindSelectBox_BankBranchSearch
'*  機能概要    : セレクターと銀行支店検索レイヤと銀行支店セレクトの紐づけ処理
'*  引数        : vSelector   : 検索ボタンや検索用領域を指すjQuery用のセレクター
'*              : vBankBranchSelect : 関数「cfInitializeBankBranchSelect」戻り値のセレクトボックスオブジェクト
'*              : vLayerLevel : レイヤ階層値。1～3。
'*              : vLayerTop   : レイヤのTOP位置。省略可。
'*              : vLayerLeft  : レイヤのLEFT位置。省略可。
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function csBindSelectBox_BankBranchSearch(vSelector, vBankBranchSelect, vLayerLevel, vLayerTop, vLayerLeft) {
    $(document).on("click", vSelector, function() {
        csShowLayer_BankBranchSearch(vBankBranchSelect, vLayerLevel, vLayerTop, vLayerLeft);
    });
}
<%
'************************************************************************
'*  JS関数名    : csShowLayer_BankBranchSearch
'*  機能概要    : 銀行支店検索レイヤの表示処理
'*  引数        : vBankBranchSelect : 関数「cfInitializeBankBranchSelect」戻り値のセレクトボックスオブジェクト
'*              : vLayerLevel : レイヤ階層値。1～3。
'*              : vLayerTop   : レイヤのTOP位置。省略可。
'*              : vLayerLeft  : レイヤのLEFT位置。省略可。
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function csShowLayer_BankBranchSearch(vBankBranchSelect, vLayerLevel, vLayerTop, vLayerLeft) {
    <%'パラメータチェック'%>
    if (!vBankBranchSelect || !vBankBranchSelect.strSelectId
                           || !isFinite(vBankBranchSelect.lngFlagNoSelect)
                           || !isFinite(vBankBranchSelect.lngValueType)) {
        alert("vBankBranchSelectが不正です＝[" + vBankBranchSelect + "]");
        return;
    }
    var $selectbox = $("#" + vBankBranchSelect.strSelectId);
    if ($selectbox.size() == 0) {
        if (xSelectObj.blnDebugMode) {
            alert("デバッグモード警告：セレクトボックスが見つかりません＝[" + vBankBranchSelect.strSelectId + "]");
        }
        return null;
    }
    if (!vLayerLevel || !isFinite(vLayerLevel) || vLayerLevel < 1 || vLayerLevel > 3) {
        if (vBankBranchSelect.blnDebugMode) {
            alert("デバッグモード警告：vLayerLevelが不正です＝[" + vLayerLevel + "]");
        }
        return;
    }
    var xlngSelBankCd = "0";
    <%' 選択銀行CD取得（銀行セレクト(シングルセレクト)が存在する場合） '%>
    if (vBankBranchSelect.objBankSelect && cfIsSingleSelectBox(vBankBranchSelect.objBankSelect.strSelectId)) {
        xlngSelBankCd = $("#" + vBankBranchSelect.objBankSelect.strSelectId).val();
    }
    <%' 関数変数の初期化処理 '%>
    cfInitialze_Select_Common_Func();
    <%'レイヤ初期化処理'%>
    agBankBranchSearch = {};
    agBankBranchSearch.strSelectId     = vBankBranchSelect.strSelectId;
    agBankBranchSearch.lngFlagNoSelect = vBankBranchSelect.lngFlagNoSelect;
    agBankBranchSearch.lngValueType    = vBankBranchSelect.lngValueType;
    agBankBranchSearch.blnDebugMode    = vBankBranchSelect.blnDebugMode ? true : false;
    agBankBranchSearch.$selectbox      = $selectbox;
    agBankBranchSearch.$option0        = $("#idOption0_" + agBankBranchSearch.strSelectId);
    agBankBranchSearch.blnMultipleFlg  = $selectbox.prop("multiple");
    agBankBranchSearch.strSelectedVal  = agSelect_Common_Func_EscapeSJIS($selectbox.val() + "");
    agBankBranchSearch.lngLayerLevel   = vLayerLevel;
    agBankBranchSearch.lngSelBankCd    = xlngSelBankCd;
    agBankBranchSearch.lngDispMaxCnt;
    agBankBranchSearch.strCodeFrom;
    agBankBranchSearch.strCodeTo;
    agBankBranchSearch.strName;
    frmBankBranchSearch.reset();
    $("#idPopupLayer_divMeisai_BankBranchSearch").html("");
    <%'閉じるボタンへの紐づけ処理'%>
    $("#idPopupLayer_btnClose_BankBranchSearch").off("click");
    $("#idPopupLayer_btnClose_BankBranchSearch").on("click", function(){cfClosePopupAtLevel(vLayerLevel)});
    <%'レイヤ表示処理'%>
    cfOpenPopupAtLevel("idPopupLayer_BankBranchSearch", vLayerLevel, vLayerTop, vLayerLeft);
    
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateInput_BankBranchSearch
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfValidateInput_BankBranchSearch() {
    <%'コードFrom：半角変換・コードチェック・半角文字数チェック(4)・大小比較チェック '%>
    var $xObj = $("#idPopupLayer_txtCodeFrom_BankBranchSearch");
    var $xObj2 = $("#idPopupLayer_txtCodeTo_BankBranchSearch");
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
    $xObj = $("#idPopupLayer_txtName_BankBranchSearch");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : csExecuteSearch_BankBranchSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
'*              : vRcdNumber  : 検索開始レコード位置
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function csExecuteSearch_BankBranchSearch(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idPopupLayer_BankBranchSearch image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agBankBranchSearch.lngDispMaxCnt = $("#idPopupLayer_selDispMaxCnt_BankBranchSearch").val();
        agBankBranchSearch.strCodeFrom   = $("#idPopupLayer_txtCodeFrom_BankBranchSearch").val();
        agBankBranchSearch.strCodeTo     = $("#idPopupLayer_txtCodeTo_BankBranchSearch").val();
        agBankBranchSearch.strName       = agSelect_Common_Func_EscapeSJIS($("#idPopupLayer_txtName_BankBranchSearch").val());
    }
    <%' Ajaxパラメータ '%>
    var xDataMap = {
         lngMode                : agSelect_Common_Mode
        ,lngLogonKigyoCd        : agSelect_Common_LogonKigyoCd
        ,strLogonUserId         : agSelect_Common_LogonUserId
        ,lngTenpoKubun          : agSelect_Common_TenpoKubun
        ,strKitenDay            : agSelect_Common_KitenDay
        ,lngDispMaxCnt          : agBankBranchSearch.lngDispMaxCnt
        ,lngFlgNoSelect         : agBankBranchSearch.lngFlagNoSelect
        ,lngValueType           : agBankBranchSearch.lngValueType
        ,lngSelBankCd           : agBankBranchSearch.lngSelBankCd
        ,strCodeFrom            : agBankBranchSearch.strCodeFrom
        ,strCodeTo              : agBankBranchSearch.strCodeTo
        ,strName                : agBankBranchSearch.strName
        ,lngPageHoukou          : vPageHoukou
        ,lngRcdNumber           : vRcdNumber
        ,blnMultipleFlg         : agBankBranchSearch.blnMultipleFlg
        ,strSelectedVal         : agBankBranchSearch.strSelectedVal
        ,blnDebugMode           : agBankBranchSearch.blnDebugMode
        ,intDefaultDBConnection : "<% = agintDefaultDBConnection %>"
    };
    <%' 待ち画像表示 '%>
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#idPopupLayer_divMeisai_BankBranchSearch"
        ,name       : "agBankBranchSearch.SearchExecute"
        ,url        : "../../common_t/selectbox_param/bank_branch/BankBranchSearch_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) {
            <%' コマンドボタンの使用不可解除 '%>
            $("#idPopupLayer_BankBranchSearch image").prop("disabled", false);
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
'*  JS関数名    : cfOnClickLink_BankBranchSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vValue    : セレクトボックス用のvalue値
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfOnClickLink_BankBranchSearch(vIndex) {
    agBankBranchSearch.$selectbox.val(vIndex);
    agBankBranchSearch.$selectbox.trigger("change");
    cfClosePopupAtLevel(agBankBranchSearch.lngLayerLevel);
}
<%
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_BankBranchSearch
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_BankBranchSearch(vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect(agBankBranchSearch.$selectbox, agBankBranchSearch.$option0, vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_BankBranchSearch
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_BankBranchSearch(vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect(agBankBranchSearch.$selectbox, agBankBranchSearch.$option0, vFlg, $("#idPopupLayer_tblMeisai_BankBranchSearch").find("input.chk_BankBranchSearch"));
}

//-->
</script>
<%
End Sub
%>
