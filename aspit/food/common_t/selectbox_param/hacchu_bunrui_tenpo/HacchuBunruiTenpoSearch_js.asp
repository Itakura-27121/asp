<!-- HacchuBunruiTenpoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiTenpoSearch_js.asp
'*  機能概要        : 店舗発注分類検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.2.10  新規作成 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeHacchuBunruiTenpoSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuBunruiTenpoSearchHeader_Param()
'*  機能概要    : 店舗発注分類検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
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
var agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox;
var agHacchuBunruiTenpoSearch<% = xSecond %>_Id_KigyoSelect;
var agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect;
var agHacchuBunruiTenpoSearch<% = xSecond %>_FlagNoSelect;
var agHacchuBunruiTenpoSearch<% = xSecond %>_ValueType;

<%'検索用パラメータ'%>
var agHacchuBunruiTenpoSearch<% = xSecond %>_DispMaxCnt;
var agHacchuBunruiTenpoSearch<% = xSecond %>_CodeFrom;
var agHacchuBunruiTenpoSearch<% = xSecond %>_CodeTo;
var agHacchuBunruiTenpoSearch<% = xSecond %>_Name;
var agHacchuBunruiTenpoSearch<% = xSecond %>_SelKigyoCd  = "0";
var agHacchuBunruiTenpoSearch<% = xSecond %>_SelTenpo = "0";


$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox   = "intHacchuBunruiTenpo";
        agHacchuBunruiTenpoSearch<% = xSecond %>_Id_KigyoSelect = "";
        agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect = "";
        agHacchuBunruiTenpoSearch<% = xSecond %>_FlagNoSelect   = "0";
        agHacchuBunruiTenpoSearch<% = xSecond %>_ValueType      = "<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agHacchuBunruiTenpoSearch<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_TenpoSelect").size()  != 0) {agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect  = $(this).children(".Id_TenpoSelect").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agHacchuBunruiTenpoSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
            agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect = $("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
        }       
        if ($("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agHacchuBunruiTenpoSearch<% = xSecond %>_FlagNoSelect = $("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
            agHacchuBunruiTenpoSearch<% = xSecond %>_ValueType = $("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
        }
        if (agHacchuBunruiTenpoSearch<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect))) {
                agHacchuBunruiTenpoSearch<% = xSecond %>_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeHacchuBunruiTenpoSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idHacchuBunruiTenpoSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateHacchuBunruiTenpoSearch<% = xSecond %>()) {
            cfExecuteHacchuBunruiTenpoSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmHacchuBunruiTenpoSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".HacchuBunruiTenpoSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $(document).on("click", "#idHacchuBunruiTenpoSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
        $(document).on("click", "#idHacchuBunruiTenpoSearchArea<% = xSecond %>_btnClear", xFuncClear);
    } else {
        if ($(".HacchuBunruiTenpoSearchAreaOpener<% = xSecond %>").live) {
            $(".HacchuBunruiTenpoSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_btnClear").live) {
            $("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeHacchuBunruiTenpoSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfInitializeHacchuBunruiTenpoSearchArea<% = xSecond %>() {
    $("#frmHacchuBunruiTenpoSearch<% = xSecond %>").get()[0].reset();
    $("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateHacchuBunruiTenpoSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfValidateHacchuBunruiTenpoSearch<% = xSecond %>() {
    var $txtCodeFrom = $("#idHacchuBunruiTenpoSearch<% = xSecond %>_txtCodeFrom");
    var $txtCodeTo = $("#idHacchuBunruiTenpoSearch<% = xSecond %>_txtCodeTo");
    var $txtName = $("#idHacchuBunruiTenpoSearch<% = xSecond %>_txtName");
    
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_jQueryObj($txtCodeFrom);
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_jQueryObj($txtCodeFrom, 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_jQueryObj($txtCodeTo);
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_jQueryObj($txtCodeTo, 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_jQueryObj($txtCodeFrom, $txtCodeTo)) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_jQueryObj($txtName);
    <%'文字数チェック(20byte) '%>
    if (!cfValidateZenkakuLength_jQueryObj($txtName, 20)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteHacchuBunruiTenpoSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfExecuteHacchuBunruiTenpoSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idHacchuBunruiTenpoSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agHacchuBunruiTenpoSearch<% = xSecond %>_DispMaxCnt = $("#idHacchuBunruiTenpoSearch<% = xSecond %>_selDispMaxCnt").val();
        agHacchuBunruiTenpoSearch<% = xSecond %>_CodeFrom   = $("#idHacchuBunruiTenpoSearch<% = xSecond %>_txtCodeFrom").val();
        agHacchuBunruiTenpoSearch<% = xSecond %>_CodeTo     = $("#idHacchuBunruiTenpoSearch<% = xSecond %>_txtCodeTo").val();
        agHacchuBunruiTenpoSearch<% = xSecond %>_Name       = $("#idHacchuBunruiTenpoSearch<% = xSecond %>_txtName").val();
        agHacchuBunruiTenpoSearch<% = xSecond %>_SelKigyoCd = "0";
        agHacchuBunruiTenpoSearch<% = xSecond %>_SelTenpo   = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiTenpoSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiTenpoSearch<% = xSecond %>_Id_KigyoSelect)) {
            agHacchuBunruiTenpoSearch<% = xSecond %>_SelKigyoCd = $("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_KigyoSelect).val();
        }
        <%' 選択店舗CD取得（店舗選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect)) {
            agHacchuBunruiTenpoSearch<% = xSecond %>_SelTenpo = $("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_TenpoSelect).val();
        }
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSearch_ajax.asp"
          , { strSelectId               : agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , intFlagMaintenanceOnly    : agSelect_Common_FlagMaintenanceOnly
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agHacchuBunruiTenpoSearch<% = xSecond %>_SelKigyoCd
            , strSelTenpo               : agHacchuBunruiTenpoSearch<% = xSecond %>_SelTenpo
            , intDispMaxCnt             : agHacchuBunruiTenpoSearch<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agHacchuBunruiTenpoSearch<% = xSecond %>_FlagNoSelect
            , intValueType              : agHacchuBunruiTenpoSearch<% = xSecond %>_ValueType
            , strCodeFrom               : agHacchuBunruiTenpoSearch<% = xSecond %>_CodeFrom
            , strCodeTo                 : agHacchuBunruiTenpoSearch<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agHacchuBunruiTenpoSearch<% = xSecond %>_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agHacchuBunruiTenpoSearch<% = xSecond %>_Id_SelectBox).val() + "")
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteHacchuBunruiTenpoSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteHacchuBunruiTenpoSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idHacchuBunruiTenpoSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_HacchuBunruiTenpoSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_HacchuBunruiTenpoSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_HacchuBunruiTenpoSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_HacchuBunruiTenpoSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_HacchuBunruiTenpoSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_HacchuBunruiTenpoSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idHacchuBunruiTenpoSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
