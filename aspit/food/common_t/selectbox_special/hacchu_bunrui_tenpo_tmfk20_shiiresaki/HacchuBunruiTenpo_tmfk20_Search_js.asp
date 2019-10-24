<!-- HacchuBunruiTenpo_tmfk20_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiTenpo_tmfk20_Search_js.asp
'*  機能概要        : 業態発注分類検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 16.2.4  新規作成 by 八太
'************************************************************************

Sub csIncludeHacchuBunruiTenpo_tmfk20_SearchHeader_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuBunruiTenpo_tmfk20_SearchHeader_Shiiresaki()
'*  機能概要    : 業態発注分類検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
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
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType;

<%'検索用パラメータ'%>
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_DispMaxCnt;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeFrom;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeTo;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Name;
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = "0";
var agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo = "0";


$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox    = "intHacchuBunruiTenpo_tmfk20";
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = "";
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect = "";
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect    = "0";
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType       = "<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_TenpoSelect").size()  != 0) {agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect = $(this).children(".Id_TenpoSelect").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect = $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_Id_TenpoSelect").size() != 0) {
            agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect = $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_Id_TenpoSelect").val();
        }       
        if ($("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect = $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").size() != 0) {
            agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType = $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").val();
        }
        if (agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect == "2") {
            if (!(agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect))) {
                agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki();
        cfOpenPopup<% = xSecond %>("idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki()) {
            cfExecuteHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".HacchuBunruiTenpo_tmfk20_SearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
        $(document).on("click", "#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
        $(document).on("click", "#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
    } else {
        if ($(".HacchuBunruiTenpo_tmfk20_SearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
            $(".HacchuBunruiTenpo_tmfk20_SearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
        }
        if ($("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
            $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
            $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeHacchuBunruiTenpo_tmfk20_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfInitializeHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki() {
    $("#frmHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki").get()[0].reset();
    $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateHacchuBunruiTenpo_tmfk20_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfValidateHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki() {
    var $txtCodeFrom = $("#idHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeFrom");
    var $txtCodeTo = $("#idHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeTo");
    var $txtName = $("#idHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_txtName");
    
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
'*  JS関数名    : cfExecuteHacchuBunruiTenpo_tmfk20_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfExecuteHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_DispMaxCnt = $("#idHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_selDispMaxCnt").val();
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeFrom   = $("#idHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeFrom").val();
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeTo     = $("#idHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeTo").val();
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Name       = $("#idHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_txtName").val();
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = "0";
        agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo  = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect)) {
            agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect).val();
        }
        <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect)) {
            agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo = $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect).val();
            var x_tmfk20_ValueType =  "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
            if ($("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect + "_ValueType").size() != 0) {
                x_tmfk20_ValueType = $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_TenpoSelect + "_ValueType").val();
            }
            if (agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo != "0") {
                switch (x_tmfk20_ValueType) {
                    case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
                    break;
                    case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
                    agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo.substr(0, 8) - 0;
                    agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo = agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo.substr(8, 4) - 0;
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
    $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20_shiiresaki/HacchuBunruiTenpo_tmfk20_Search_ajax.asp"
          , { strSelectId               : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
            , lngSelKigyoCd             : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd
            , strSelTenpo               : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_SelTenpo
            , intDispMaxCnt             : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_DispMaxCnt
            , intFlgNoSelect            : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect
            , intValueType              : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType
            , strCodeFrom               : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeFrom
            , strCodeTo                 : agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox).prop("multiple")
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox).val() + "")
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CallBack(text, status);}
        );
}
function cfExecuteHacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_HacchuBunruiTenpo_tmfk20_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfOnClickLink_HacchuBunruiTenpo_tmfk20_Search<% = xSecond %>_Shiiresaki(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_HacchuBunruiTenpo_tmfk20_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfOnChangeCheckBox_HacchuBunruiTenpo_tmfk20_SearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_HacchuBunruiTenpo_tmfk20_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfChangeAllCheckbox_HacchuBunruiTenpo_tmfk20_SearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idHacchuBunruiTenpo_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
