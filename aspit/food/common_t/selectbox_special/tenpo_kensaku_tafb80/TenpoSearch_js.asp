<!-- TenpoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoSearch_js.asp
'*  機能概要        : 店舗検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 14.4.9   「(ID名)_IdGyotaiSelect」追加に対応 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.3.12  企業セレクトの「DataFilterKubun」オプションに対応 by 吉村
'*                  : Rev 15.3.16  iPhone対応 by 吉村
'*                  : Rev 15.3.17  cfChangeAllCheckbox_TenpoSearchMultiSelectのバグ修正 by 吉村
'*                  : Rev 15.4.16  「FlagNoSelect」オプションに値2の動作を追加 by 吉村
'************************************************************************

Sub csIncludeTenpoKensakuSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpoKensakuSearchHeader_Param()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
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
var agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox;
var agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect;
var agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect;
var agTenpoKensakuSearch<% = xSecond %>_FlagNoSelect;
var agTenpoKensakuSearch<% = xSecond %>_ValueTypeGyotai;
var agTenpoKensakuSearch<% = xSecond %>_Id_BunsekiGroup;<%'現在、"Id_BunsekiGroup"は指定されていない模様。"selBunsekiGroup"が定義されているのは売上比較分析(tar810)のみ'%>
<%'検索用パラメータ'%>
var agTenpoKensakuSearch<% = xSecond %>_DispMaxCnt;
var agTenpoKensakuSearch<% = xSecond %>_CodeFrom;
var agTenpoKensakuSearch<% = xSecond %>_CodeTo;
var agTenpoKensakuSearch<% = xSecond %>_Name;
var agTenpoKensakuSearch<% = xSecond %>_SelKigyoCd;
var agTenpoKensakuSearch<% = xSecond %>_SelSelGyotai;
var agTenpoKensakuSearch<% = xSecond %>_KigyoDataFilterKubun;
var agTenpoKensakuSearch<% = xSecond %>_BunsekiGroup;
var agTenpoKensakuSearch<% = xSecond %>_FlgTenpoTanka;
var agTenpoKensakuSearch<% = xSecond %>_FlgHacchuBunrui;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'店舗検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox    = "idTenpoKensakuSelector";
        agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect  = "";
        agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect = "";
        agTenpoKensakuSearch<% = xSecond %>_FlagNoSelect    = "0";
        agTenpoKensakuSearch<% = xSecond %>_ValueTypeGyotai = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
        agTenpoKensakuSearch<% = xSecond %>_Id_BunsekiGroup = "selBunsekiGroup";
        agTenpoKensakuSearch<% = xSecond %>_FlgTenpoTanka = "9";
        agTenpoKensakuSearch<% = xSecond %>_FlgHacchuBunrui = "0";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_BunsekiGroup").size() != 0) {agTenpoKensakuSearch<% = xSecond %>_Id_BunsekiGroup = $(this).children(".Id_BunsekiGroup").val();}
        if ($(this).children(".FlgTenpoTanka").size()   != 0) {agTenpoKensakuSearch<% = xSecond %>_FlgTenpoTanka   = $(this).children(".FlgTenpoTanka").val();}
        if ($(this).children(".FlgHacchuBunrui").size() != 0) {agTenpoKensakuSearch<% = xSecond %>_FlgHacchuBunrui = $(this).children(".FlgHacchuBunrui").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").size() != 0) {
            agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").val();
        }
        if ($("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agTenpoKensakuSearch<% = xSecond %>_FlagNoSelect = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect + "_ValueType").size() != 0) {
            agTenpoKensakuSearch<% = xSecond %>_ValueTypeGyotai = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect + "_ValueType").val();
        }
        if (agTenpoKensakuSearch<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect))) {
                agTenpoKensakuSearch<% = xSecond %>_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeTenpoKensakuSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idTenpoKensakuSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateTenpoKensakuSearch<% = xSecond %>()) {
            cfExecuteTenpoKensakuSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmTenpoKensakuSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".TenpoKensakuSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $("#idTenpoKensakuSearchArea<% = xSecond %>_btnSearch").on("click", xFuncSearch);
        $("#idTenpoKensakuSearchArea<% = xSecond %>_btnClear").on("click", xFuncClear);
    } else {
        if ($(".TenpoKensakuSearchAreaOpener<% = xSecond %>").live) {
            $(".TenpoKensakuSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idTenpoKensakuSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idTenpoKensakuSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idTenpoKensakuSearchArea<% = xSecond %>_btnClear").live) {
            $("#idTenpoKensakuSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpoKensakuSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfInitializeTenpoKensakuSearchArea<% = xSecond %>() {
    $("#frmTenpoKensakuSearch<% = xSecond %>").get()[0].reset();
    $("#idTenpoKensakuSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpoKensakuSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfValidateTenpoKensakuSearch<% = xSecond %>() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idTenpoKensakuSearch<% = xSecond %>_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idTenpoKensakuSearch<% = xSecond %>_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idTenpoKensakuSearch<% = xSecond %>_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idTenpoKensakuSearch<% = xSecond %>_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idTenpoKensakuSearch<% = xSecond %>_txtCodeFrom", "idTenpoKensakuSearch<% = xSecond %>_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idTenpoKensakuSearch<% = xSecond %>_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idTenpoKensakuSearch<% = xSecond %>_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpoKensakuSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfExecuteTenpoKensakuSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idTenpoKensakuSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agTenpoKensakuSearch<% = xSecond %>_DispMaxCnt = $("#idTenpoKensakuSearch<% = xSecond %>_selDispMaxCnt").val();
        agTenpoKensakuSearch<% = xSecond %>_CodeFrom   = $("#idTenpoKensakuSearch<% = xSecond %>_txtCodeFrom").val();
        agTenpoKensakuSearch<% = xSecond %>_CodeTo     = $("#idTenpoKensakuSearch<% = xSecond %>_txtCodeTo").val();
        agTenpoKensakuSearch<% = xSecond %>_Name       = $("#idTenpoKensakuSearch<% = xSecond %>_txtName").val();
        agTenpoKensakuSearch<% = xSecond %>_SelKigyoCd = "0";
        agTenpoKensakuSearch<% = xSecond %>_KigyoDataFilterKubun = "<% = G_CON_KIGYO_DATA_FILTER_NONE %>";
        agTenpoKensakuSearch<% = xSecond %>_SelSelGyotai = "0";
        agTenpoKensakuSearch<% = xSecond %>_BunsekiGroup = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect)) {
            agTenpoKensakuSearch<% = xSecond %>_SelKigyoCd = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect).val();
        }
        if ($("#" + agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect + "_DataFilterKubun").size() != 0) {
            agTenpoKensakuSearch<% = xSecond %>_KigyoDataFilterKubun = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_KigyoSelect + "_DataFilterKubun").val();
        }
        <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
        if (agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect)) {
            agTenpoKensakuSearch<% = xSecond %>_SelSelGyotai = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_GyotaiSelect).val();
            switch (agTenpoKensakuSearch<% = xSecond %>_ValueTypeGyotai) {
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
                break;
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
                if (agTenpoKensakuSearch<% = xSecond %>_SelSelGyotai.length >= 8) {
                    agTenpoKensakuSearch<% = xSecond %>_SelSelGyotai = agTenpoKensakuSearch<% = xSecond %>_SelSelGyotai.substring(8) - 0;
                }
                break;
            }
        }
        <%' 選択分析グループ取得（分析グループ選択(シングルセレクト)が存在する場合） '%>
        if (agTenpoKensakuSearch<% = xSecond %>_Id_BunsekiGroup != "" && cfIsSingleSelectBox(agTenpoKensakuSearch<% = xSecond %>_Id_BunsekiGroup)) {
            agTenpoKensakuSearch<% = xSecond %>_BunsekiGroup = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_BunsekiGroup).val();
        }
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    var xTenpoKubun = $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
    if (xTenpoKubun == undefined || xTenpoKubun == "") {
        xTenpoKubun = agSelect_Common_TenpoKubun;
    }
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idTenpoKensakuSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/tenpo_kensaku_tafb80/TenpoSearch_ajax.asp"
          , { strSelectId               : agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : xTenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agTenpoKensakuSearch<% = xSecond %>_SelKigyoCd
            , strSelGyotai              : agTenpoKensakuSearch<% = xSecond %>_SelSelGyotai
            , intKigyoDataFilterKubun   : agTenpoKensakuSearch<% = xSecond %>_KigyoDataFilterKubun
            , intDispMaxCnt             : agTenpoKensakuSearch<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agTenpoKensakuSearch<% = xSecond %>_FlagNoSelect
            , strCodeFrom               : agTenpoKensakuSearch<% = xSecond %>_CodeFrom
            , strCodeTo                 : agTenpoKensakuSearch<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agTenpoKensakuSearch<% = xSecond %>_Name)
            , strBunsekiGroup           : agTenpoKensakuSearch<% = xSecond %>_BunsekiGroup
            , intFilterTankaKubun       : agTenpoKensakuSearch<% = xSecond %>_FlgTenpoTanka
            , intRequireHacchuBunrui    : agTenpoKensakuSearch<% = xSecond %>_FlgHacchuBunrui
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : $("#" + agTenpoKensakuSearch<% = xSecond %>_Id_SelectBox).val() + ""
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteTenpoKensakuSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteTenpoKensakuSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idTenpoKensakuSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idTenpoKensakuSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
        if (window.console) {
            if (window.console.log) {
                window.console.log("cfExecuteTenpoKensakuSearch", text);
            }
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_TenpoKensakuSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfOnClickLink_TenpoKensakuSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_TenpoKensakuSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfOnChangeCheckBox_TenpoKensakuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_TenpoKensakuSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfChangeAllCheckbox_TenpoKensakuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idTenpoKensakuSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
