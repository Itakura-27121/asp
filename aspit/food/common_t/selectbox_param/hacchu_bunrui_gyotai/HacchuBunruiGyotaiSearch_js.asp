<!-- HacchuBunruiGyotaiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotaiSearch_js.asp
'*  機能概要        : 業態発注分類検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.2.10  新規作成 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeHacchuBunruiGyotaiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuBunruiGyotaiSearchHeader_Param()
'*  機能概要    : 業態発注分類検索レイヤー用のJavascript定義文を作成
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
var agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_KigyoSelect;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_FlagNoSelect;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_ValueType;

<%'検索用パラメータ'%>
var agHacchuBunruiGyotaiSearch<% = xSecond %>_DispMaxCnt;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_CodeFrom;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_CodeTo;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_Name;
var agHacchuBunruiGyotaiSearch<% = xSecond %>_SelKigyoCd = "0";
var agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai = "0";


$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox    = "intHacchuBunruiGyotai";
        agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_KigyoSelect  = "";
        agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect = "";
        agHacchuBunruiGyotaiSearch<% = xSecond %>_FlagNoSelect    = "0";
        agHacchuBunruiGyotaiSearch<% = xSecond %>_ValueType       = "<% = G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_TenpoSelect").size()  != 0) {agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect  = $(this).children(".Id_TenpoSelect").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").size() != 0) {
            agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect = $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").val();
        }       
        if ($("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agHacchuBunruiGyotaiSearch<% = xSecond %>_FlagNoSelect = $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
            agHacchuBunruiGyotaiSearch<% = xSecond %>_ValueType = $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
        }
        if (agHacchuBunruiGyotaiSearch<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect))) {
                agHacchuBunruiGyotaiSearch<% = xSecond %>_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeHacchuBunruiGyotaiSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idHacchuBunruiGyotaiSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateHacchuBunruiGyotaiSearch<% = xSecond %>()) {
            cfExecuteHacchuBunruiGyotaiSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmHacchuBunruiGyotaiSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".HacchuBunruiGyotaiSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $(document).on("click", "#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
        $(document).on("click", "#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_btnClear", xFuncClear);
    } else {
        if ($(".HacchuBunruiGyotaiSearchAreaOpener<% = xSecond %>").live) {
            $(".HacchuBunruiGyotaiSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_btnClear").live) {
            $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeHacchuBunruiGyotaiSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfInitializeHacchuBunruiGyotaiSearchArea<% = xSecond %>() {
    $("#frmHacchuBunruiGyotaiSearch<% = xSecond %>").get()[0].reset();
    $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateHacchuBunruiGyotaiSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfValidateHacchuBunruiGyotaiSearch<% = xSecond %>() {
    var $txtCodeFrom = $("#idHacchuBunruiGyotaiSearch<% = xSecond %>_txtCodeFrom");
    var $txtCodeTo = $("#idHacchuBunruiGyotaiSearch<% = xSecond %>_txtCodeTo");
    var $txtName = $("#idHacchuBunruiGyotaiSearch<% = xSecond %>_txtName");
    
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
'*  JS関数名    : cfExecuteHacchuBunruiGyotaiSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfExecuteHacchuBunruiGyotaiSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agHacchuBunruiGyotaiSearch<% = xSecond %>_DispMaxCnt = $("#idHacchuBunruiGyotaiSearch<% = xSecond %>_selDispMaxCnt").val();
        agHacchuBunruiGyotaiSearch<% = xSecond %>_CodeFrom   = $("#idHacchuBunruiGyotaiSearch<% = xSecond %>_txtCodeFrom").val();
        agHacchuBunruiGyotaiSearch<% = xSecond %>_CodeTo     = $("#idHacchuBunruiGyotaiSearch<% = xSecond %>_txtCodeTo").val();
        agHacchuBunruiGyotaiSearch<% = xSecond %>_Name       = $("#idHacchuBunruiGyotaiSearch<% = xSecond %>_txtName").val();
        agHacchuBunruiGyotaiSearch<% = xSecond %>_SelKigyoCd = "0";
        agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai   = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_KigyoSelect)) {
            agHacchuBunruiGyotaiSearch<% = xSecond %>_SelKigyoCd = $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_KigyoSelect).val();
        }
        <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect)) {
            agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai = $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect).val();
            var xGyotaiValueType =  "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
            if ($("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect + "_ValueType").size() != 0) {
                xGyotaiValueType = $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_GyotaiSelect + "_ValueType").val();
            }
            if (agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai != "0") {
                switch (xGyotaiValueType) {
                case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
                    break;
                case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
                    agHacchuBunruiGyotaiSearch<% = xSecond %>_SelKigyoCd = agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai.substr(0, 8) - 0;
                    agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai  = agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai.substr(8, 4) - 0;
                    break;
                }
            }
        }
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSearch_ajax.asp"
          , { strSelectId               : agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agHacchuBunruiGyotaiSearch<% = xSecond %>_SelKigyoCd
            , strSelGyotai              : agHacchuBunruiGyotaiSearch<% = xSecond %>_SelGyotai
            , intDispMaxCnt             : agHacchuBunruiGyotaiSearch<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agHacchuBunruiGyotaiSearch<% = xSecond %>_FlagNoSelect
            , intValueType              : agHacchuBunruiGyotaiSearch<% = xSecond %>_ValueType
            , strCodeFrom               : agHacchuBunruiGyotaiSearch<% = xSecond %>_CodeFrom
            , strCodeTo                 : agHacchuBunruiGyotaiSearch<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agHacchuBunruiGyotaiSearch<% = xSecond %>_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agHacchuBunruiGyotaiSearch<% = xSecond %>_Id_SelectBox).val() + "")
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteHacchuBunruiGyotaiSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteHacchuBunruiGyotaiSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_HacchuBunruiGyotaiSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_HacchuBunruiGyotaiSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_HacchuBunruiGyotaiSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_HacchuBunruiGyotaiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_HacchuBunruiGyotaiSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 15.2.10  新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_HacchuBunruiGyotaiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idHacchuBunruiGyotaiSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
