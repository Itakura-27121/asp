<!-- HacchuBunrui_tg_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunrui_tg_Search_js.asp
'*  機能概要        : 発注分類検索レイヤー(tg用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.1.30  新規作成 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.3.16  iPhone対応 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeHacchuBunrui_tg_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuBunrui_tg_SearchHeader_Param()
'*  機能概要    : 発注分類検索レイヤー(tg用)用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（HTMLのID）
Dim xSecond
    xSecond = cfIIf(vblnIsSecond, "Second", "")
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox      = "lngHacchuBunrui_tg";
var agHacchuBunrui_tg_Search<% = xSecond %>_Id_KigyoSelect    = "";
var agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect    = "";
var agHacchuBunrui_tg_Search<% = xSecond %>_Id_BumonSelect    = "";
var agHacchuBunrui_tg_Search<% = xSecond %>_FlagNoSelect      = "0";
var agHacchuBunrui_tg_Search<% = xSecond %>_EnableNotIncluded = "0";
var agHacchuBunrui_tg_Search<% = xSecond %>_EnableIncludedAny = "0";
var agHacchuBunrui_tg_Search<% = xSecond %>_UseDateFrom       = "";
var agHacchuBunrui_tg_Search<% = xSecond %>_UseDateTo         = "";

<%'検索用パラメータ'%>
var agHacchuBunrui_tg_Search<% = xSecond %>_DispMaxCnt;
var agHacchuBunrui_tg_Search<% = xSecond %>_CodeFrom;
var agHacchuBunrui_tg_Search<% = xSecond %>_CodeTo;
var agHacchuBunrui_tg_Search<% = xSecond %>_Name;
var agHacchuBunrui_tg_Search<% = xSecond %>_SelKigyoCd  = "0";
var agHacchuBunrui_tg_Search<% = xSecond %>_SelTenpo    = "0";
var agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon    = "0";


$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox      = "lngHacchuBunrui_tg";
        agHacchuBunrui_tg_Search<% = xSecond %>_Id_KigyoSelect    = "";
        agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect    = "";
        agHacchuBunrui_tg_Search<% = xSecond %>_Id_BumonSelect    = "";
        agHacchuBunrui_tg_Search<% = xSecond %>_FlagNoSelect      = "0";
        agHacchuBunrui_tg_Search<% = xSecond %>_EnableNotIncluded = "0";
        agHacchuBunrui_tg_Search<% = xSecond %>_EnableIncludedAny = "0";
        agHacchuBunrui_tg_Search<% = xSecond %>_UseDateFrom       = "";
        agHacchuBunrui_tg_Search<% = xSecond %>_UseDateTo         = "";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_Id_KigyoSelect = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
        }       
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_IdBumonSelect").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_Id_BumonSelect = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_IdBumonSelect").val();
        }       
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_FlagNoSelect = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_EnableNotIncluded").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_EnableNotIncluded = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_EnableNotIncluded").val();
        }
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_EnableIncludedAny").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_EnableIncludedAny = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_EnableIncludedAny").val();
        }
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_UseDateFrom").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_UseDateFrom = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_UseDateFrom").val();
        }
        if ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_UseDateTo").size() != 0) {
            agHacchuBunrui_tg_Search<% = xSecond %>_UseDateTo = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "_UseDateTo").val();
        }
        if (agHacchuBunrui_tg_Search<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect))) {
                agHacchuBunrui_tg_Search<% = xSecond %>_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeHacchuBunrui_tg_SearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idHacchuBunrui_tg_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateHacchuBunrui_tg_Search<% = xSecond %>()) {
            cfExecuteHacchuBunrui_tg_Search<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmHacchuBunrui_tg_Search<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".HacchuBunrui_tg_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_btnSearch").on("click", xFuncSearch);
        $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_btnClear").on("click", xFuncClear);
    } else {
        if ($(".HacchuBunrui_tg_SearchAreaOpener<% = xSecond %>").live) {
            $(".HacchuBunrui_tg_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_btnSearch").live) {
            $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_btnClear").live) {
            $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeHacchuBunrui_tg_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
%>
function cfInitializeHacchuBunrui_tg_SearchArea<% = xSecond %>() {
    $("#frmHacchuBunrui_tg_Search<% = xSecond %>").get()[0].reset();
    $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateHacchuBunrui_tg_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
%>
function cfValidateHacchuBunrui_tg_Search<% = xSecond %>() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeFrom", "idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idHacchuBunrui_tg_Search<% = xSecond %>_txtName");
    <%'文字数チェック(20byte) '%>
    if (!cfValidateZenkakuLength_ById("idHacchuBunrui_tg_Search<% = xSecond %>_txtName", 20)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteHacchuBunrui_tg_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
%>
function cfExecuteHacchuBunrui_tg_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idHacchuBunrui_tg_SearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agHacchuBunrui_tg_Search<% = xSecond %>_DispMaxCnt = $("#idHacchuBunrui_tg_Search<% = xSecond %>_selDispMaxCnt").val();
        agHacchuBunrui_tg_Search<% = xSecond %>_CodeFrom   = $("#idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeFrom").val();
        agHacchuBunrui_tg_Search<% = xSecond %>_CodeTo     = $("#idHacchuBunrui_tg_Search<% = xSecond %>_txtCodeTo").val();
        agHacchuBunrui_tg_Search<% = xSecond %>_Name       = $("#idHacchuBunrui_tg_Search<% = xSecond %>_txtName").val();
        agHacchuBunrui_tg_Search<% = xSecond %>_SelKigyoCd  = "0";
        agHacchuBunrui_tg_Search<% = xSecond %>_SelTenpo    = "0";
        agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon    = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunrui_tg_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agHacchuBunrui_tg_Search<% = xSecond %>_Id_KigyoSelect)) {
            agHacchuBunrui_tg_Search<% = xSecond %>_SelKigyoCd = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_KigyoSelect).val();
        }
        <%' 選択店舗CD取得（店舗選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect)) {
            agHacchuBunrui_tg_Search<% = xSecond %>_SelTenpo = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_TenpoSelect).val();
        }
        <%' 選択部門の値取得（部門選択(シングルセレクト)が存在する場合） %>
        if (agHacchuBunrui_tg_Search<% = xSecond %>_Id_BumonSelect != "" && cfIsSingleSelectBox(agHacchuBunrui_tg_Search<% = xSecond %>_Id_BumonSelect)) {
            agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon = $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_BumonSelect).val();
            if (agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon == "") {
                agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon = "0";
            }
            switch ($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_BumonSelect + "_ValueType").val()) {
            case "<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>":
                break;
            case "<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>":
                agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon = agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon.substr(0, 4) - 0;
                break;
            }
        }
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST", cache: false});
    $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/hacchu_bunrui_tg/HacchuBunrui_tg_Search_ajax.asp"
          , { strSelectId               : agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agHacchuBunrui_tg_Search<% = xSecond %>_SelKigyoCd
            , strSelTenpo               : agHacchuBunrui_tg_Search<% = xSecond %>_SelTenpo
            , strSelBumon               : agHacchuBunrui_tg_Search<% = xSecond %>_SelBumon
            , strUseDateFrom            : agHacchuBunrui_tg_Search<% = xSecond %>_UseDateFrom
            , strUseDateTo              : agHacchuBunrui_tg_Search<% = xSecond %>_UseDateTo
            , intDispMaxCnt             : agHacchuBunrui_tg_Search<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agHacchuBunrui_tg_Search<% = xSecond %>_FlagNoSelect
            , intEnableNotIncluded      : agHacchuBunrui_tg_Search<% = xSecond %>_EnableNotIncluded
            , intEnableIncludedAny      : agHacchuBunrui_tg_Search<% = xSecond %>_EnableIncludedAny
            , strCodeFrom               : agHacchuBunrui_tg_Search<% = xSecond %>_CodeFrom
            , strCodeTo                 : agHacchuBunrui_tg_Search<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agHacchuBunrui_tg_Search<% = xSecond %>_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agHacchuBunrui_tg_Search<% = xSecond %>_Id_SelectBox).val() + "")
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteHacchuBunrui_tg_Search<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteHacchuBunrui_tg_Search<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idHacchuBunrui_tg_SearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <%' If vblnDebugMode Then %>
        $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <%' End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_HacchuBunrui_tg_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 発注分類がシングルセレクトの場合
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_HacchuBunrui_tg_Search<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_HacchuBunrui_tg_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 発注分類がマルチセレクトの場合
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_HacchuBunrui_tg_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_HacchuBunrui_tg_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 発注分類がマルチセレクトの場合
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_HacchuBunrui_tg_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idHacchuBunrui_tg_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}
//-->
</script>
<%
End Sub
%>
