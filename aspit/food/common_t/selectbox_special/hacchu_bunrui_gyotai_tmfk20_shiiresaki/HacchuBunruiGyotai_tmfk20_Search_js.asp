<!-- HacchuBunruiGyotai_tmfk20_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotai_tmfk20_Search_js.asp
'*  機能概要        : 業態発注分類検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 16.2.4  新規作成 by 八太
'************************************************************************

Sub csIncludeHacchuBunruiGyotai_tmfk20_SearchHeader_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuBunruiGyotai_tmfk20_SearchHeader_Shiiresaki()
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
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType;

<%'検索用パラメータ'%>
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_DispMaxCnt;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeFrom;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeTo;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Name;
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = "0";
var agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai = "0";


$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox    = "intHacchuBunruiGyotai_tmfk20";
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = "";
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect = "";
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect    = "0";
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType       = "<% = G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_GyotaiSelect").size() != 0) {agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect = $(this).children(".Id_GyotaiSelect").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_Id_KigyoSelect").size() != 0) {
            agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect = $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_Id_KigyoSelect").val();
        }
        if ($("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_Id_GyotaiSelect").size() != 0) {
            agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect = $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_Id_GyotaiSelect").val();
        }       
        if ($("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect = $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").size() != 0) {
            agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType = $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").val();
        }
        if (agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect == "2") {
            if (!(agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect))) {
                agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki();
        cfOpenPopup<% = xSecond %>("idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki()) {
            cfExecuteHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".HacchuBunruiGyotai_tmfk20_SearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
        $(document).on("click", "#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
        $(document).on("click", "#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
    } else {
        if ($(".HacchuBunruiGyotai_tmfk20_SearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
            $(".HacchuBunruiGyotai_tmfk20_SearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
        }
        if ($("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
            $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
            $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeHacchuBunruiGyotai_tmfk20_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfInitializeHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki() {
    $("#frmHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki").get()[0].reset();
    $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateHacchuBunruiGyotai_tmfk20_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfValidateHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki() {
    var $txtCodeFrom = $("#idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeFrom");
    var $txtCodeTo = $("#idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeTo");
    var $txtName = $("#idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtName");
    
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
'*  JS関数名    : cfExecuteHacchuBunruiGyotai_tmfk20_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfExecuteHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_DispMaxCnt = $("#idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_selDispMaxCnt").val();
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeFrom   = $("#idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeFrom").val();
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeTo     = $("#idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeTo").val();
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Name       = $("#idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtName").val();
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = "0";
        agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai  = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect != "" && cfIsSingleSelectBox(agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect)) {
            agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_KigyoSelect).val();
        }
        <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
        if (agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect)) {
            agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai = $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect).val();
            var x_tmfk20_ValueType =  "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
            if ($("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect + "_ValueType").size() != 0) {
                x_tmfk20_ValueType = $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_GyotaiSelect + "_ValueType").val();
            }
            if (agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai != "0") {
                switch (x_tmfk20_ValueType) {
                case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
                    break;
                case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
                    agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai.substr(0, 8) - 0;
                    agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai = agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai.substr(8, 4) - 0;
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
    $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20_shiiresaki/HacchuBunruiGyotai_tmfk20_Search_ajax.asp"
          , { strSelectId               : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
            , lngSelKigyoCd             : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelKigyoCd
            , strSelGyotai              : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_SelGyotai
            , intDispMaxCnt             : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_DispMaxCnt
            , intFlgNoSelect            : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_FlagNoSelect
            , intValueType              : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_ValueType
            , strCodeFrom               : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeFrom
            , strCodeTo                 : agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox).prop("multiple")
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_Id_SelectBox).val() + "")
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CallBack(text, status);}
        );
}
function cfExecuteHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_HacchuBunruiGyotai_tmfk20_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfOnClickLink_HacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_HacchuBunruiGyotai_tmfk20_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfOnChangeCheckBox_HacchuBunruiGyotai_tmfk20_SearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_HacchuBunruiGyotai_tmfk20_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
function cfChangeAllCheckbox_HacchuBunruiGyotai_tmfk20_SearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
