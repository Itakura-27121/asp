<!-- Tenpo_tmfk10_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tmfk10_Search_js.asp
'*  機能概要        : 店舗検索レイヤー共通Javascript処理
'*  備考            : selectbox/tenpoより流用
'*  更新履歴        : Rev 15.10.21 新規作成 by 八太
'************************************************************************

Sub csIncludeTenpo_tmfk10_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpo_tmfk10_SearchHeader_Param()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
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
var agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox;
var agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect;
var agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect;
var agTenpo_tmfk10_Search<% = xSecond %>_FlagNoSelect;
var agTenpo_tmfk10_Search<% = xSecond %>_ValueTypeGyotai;
var agTenpo_tmfk10_Search<% = xSecond %>_Id_SearchType;
<%'検索用パラメータ'%>
var agTenpo_tmfk10_Search<% = xSecond %>_DispMaxCnt;
var agTenpo_tmfk10_Search<% = xSecond %>_CodeFrom;
var agTenpo_tmfk10_Search<% = xSecond %>_CodeTo;
var agTenpo_tmfk10_Search<% = xSecond %>_Name;
var agTenpo_tmfk10_Search<% = xSecond %>_SelKigyoCd;
var agTenpo_tmfk10_Search<% = xSecond %>_SelSelGyotai;
var agTenpo_tmfk10_Search<% = xSecond %>_SearchType;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox    = "idTenpoSelector";
        agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect  = "";
        agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect = "";
        agTenpo_tmfk10_Search<% = xSecond %>_FlagNoSelect    = "0";
        agTenpo_tmfk10_Search<% = xSecond %>_ValueTypeGyotai = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
        agTenpo_tmfk10_Search<% = xSecond %>_Id_SearchType   = "0";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_SearchType").size()   != 0) {agTenpo_tmfk10_Search<% = xSecond %>_Id_SearchType   = $(this).children(".Id_SearchType").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect = $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").size() != 0) {
            agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect = $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").val();
        }
        if ($("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agTenpo_tmfk10_Search<% = xSecond %>_FlagNoSelect = $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect + "_ValueType").size() != 0) {
            agTenpo_tmfk10_Search<% = xSecond %>_ValueTypeGyotai = $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect + "_ValueType").val();
        }
        if (agTenpo_tmfk10_Search<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect))) {
                agTenpo_tmfk10_Search<% = xSecond %>_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeTenpo_tmfk10_SearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idTenpo_tmfk10_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateTenpo_tmfk10_Search<% = xSecond %>()) {
            cfExecuteTenpo_tmfk10_Search<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmTenpo_tmfk10_Search<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".Tenpo_tmfk10_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_btnSearch").on("click", xFuncSearch);
        $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_btnClear").on("click", xFuncClear);
    } else {
        if ($(".Tenpo_tmfk10_SearchAreaOpener<% = xSecond %>").live) {
            $(".Tenpo_tmfk10_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idTenpo_tmfk10_SearchArea<% = xSecond %>_btnSearch").live) {
            $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idTenpo_tmfk10_SearchArea<% = xSecond %>_btnClear").live) {
            $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpo_tmfk10_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function cfInitializeTenpo_tmfk10_SearchArea<% = xSecond %>() {
    $("#frmTenpo_tmfk10_Search<% = xSecond %>").get()[0].reset();
    $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpo_tmfk10_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function cfValidateTenpo_tmfk10_Search<% = xSecond %>() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idTenpo_tmfk10_Search<% = xSecond %>_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idTenpo_tmfk10_Search<% = xSecond %>_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idTenpo_tmfk10_Search<% = xSecond %>_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idTenpo_tmfk10_Search<% = xSecond %>_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idTenpo_tmfk10_Search<% = xSecond %>_txtCodeFrom", "idTenpo_tmfk10_Search<% = xSecond %>_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idTenpo_tmfk10_Search<% = xSecond %>_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idTenpo_tmfk10_Search<% = xSecond %>_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpo_tmfk10_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function cfExecuteTenpo_tmfk10_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idTenpo_tmfk10_SearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agTenpo_tmfk10_Search<% = xSecond %>_DispMaxCnt = $("#idTenpo_tmfk10_Search<% = xSecond %>_selDispMaxCnt").val();
        agTenpo_tmfk10_Search<% = xSecond %>_CodeFrom   = $("#idTenpo_tmfk10_Search<% = xSecond %>_txtCodeFrom").val();
        agTenpo_tmfk10_Search<% = xSecond %>_CodeTo     = $("#idTenpo_tmfk10_Search<% = xSecond %>_txtCodeTo").val();
        agTenpo_tmfk10_Search<% = xSecond %>_Name       = $("#idTenpo_tmfk10_Search<% = xSecond %>_txtName").val();
        agTenpo_tmfk10_Search<% = xSecond %>_SelKigyoCd = "0";
        agTenpo_tmfk10_Search<% = xSecond %>_SelSelGyotai = "0";
        agTenpo_tmfk10_Search<% = xSecond %>_SearchType   = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect)) {
            agTenpo_tmfk10_Search<% = xSecond %>_SelKigyoCd = $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_KigyoSelect).val();
        }
        <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
        if (agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect)) {
            agTenpo_tmfk10_Search<% = xSecond %>_SelSelGyotai = $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_GyotaiSelect).val();
            switch (agTenpo_tmfk10_Search<% = xSecond %>_ValueTypeGyotai) {
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
                break;
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
                if (agTenpo_tmfk10_Search<% = xSecond %>_SelSelGyotai.length >= 8) {
                    agTenpo_tmfk10_Search<% = xSecond %>_SelSelGyotai = agTenpo_tmfk10_Search<% = xSecond %>_SelSelGyotai.substring(8) - 0;
                }
                break;
            }
        }
        <% '検索タイプ（全件、未登録のみ、登録済みのみ）の設定' %>
        agTenpo_tmfk10_Search<% = xSecond %>_SearchType = agTenpo_tmfk10_Search<% = xSecond %>_Id_SearchType;
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/tenpo_tmfk10/Tenpo_tmfk10_Search_ajax.asp"
          , { strSelectId               : agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agTenpo_tmfk10_Search<% = xSecond %>_SelKigyoCd
            , strSelGyotai              : agTenpo_tmfk10_Search<% = xSecond %>_SelSelGyotai
            , intDispMaxCnt             : agTenpo_tmfk10_Search<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agTenpo_tmfk10_Search<% = xSecond %>_FlagNoSelect
            , strCodeFrom               : agTenpo_tmfk10_Search<% = xSecond %>_CodeFrom
            , strCodeTo                 : agTenpo_tmfk10_Search<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agTenpo_tmfk10_Search<% = xSecond %>_Name)
            , intSearchType             : agTenpo_tmfk10_Search<% = xSecond %>_SearchType
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : $("#" + agTenpo_tmfk10_Search<% = xSecond %>_Id_SelectBox).val() + ""
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteTenpo_tmfk10_Search<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteTenpo_tmfk10_Search<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idTenpo_tmfk10_SearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
        if (window.console) {
            if (window.console.log) {
                window.console.log("cfExecuteTenpo_tmfk10_Search", text);
            }
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Tenpo_tmfk10_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function cfOnClickLink_Tenpo_tmfk10_Search<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Tenpo_tmfk10_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function cfOnChangeCheckBox_Tenpo_tmfk10_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_Tenpo_tmfk10_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function cfChangeAllCheckbox_Tenpo_tmfk10_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idTenpo_tmfk10_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
