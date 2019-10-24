<!-- KigyoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoSearch_js.asp
'*  機能概要        : 企業検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 16.11.15   新規作成 by 力久
'************************************************************************

Sub csIncludeKigyoKensakuSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKigyoSearchHeader_Param()
'*  機能概要    : 企業検索レイヤー用のJavascript定義文を作成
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
var agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox;
var agKigyoKensakuSearch<% = xSecond %>_FlagNoSelect;
var agKigyoKensakuSearch<% = xSecond %>_ValueType;
var agKigyoKensakuSearch<% = xSecond %>_DataFilterKubun;

<%'検索用パラメータ'%>
var agKigyoKensakuSearch<% = xSecond %>_DispMaxCnt;
var agKigyoKensakuSearch<% = xSecond %>_CodeFrom;
var agKigyoKensakuSearch<% = xSecond %>_CodeTo;
var agKigyoKensakuSearch<% = xSecond %>_Name;


$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'企業検索レイヤ表示処理の定義'%>
    var xKensakuFuncShowLayer = function() {
        agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox = "idKigyoKensakuSelector";
        agKigyoKensakuSearch<% = xSecond %>_FlagNoSelect = "0";
        agKigyoKensakuSearch<% = xSecond %>_ValueType    = "<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>";
        agKigyoKensakuSearch<% = xSecond %>_DataFilterKubun    = "<% = G_CON_KIGYO_DATA_FILTER_NONE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size() != 0) {agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".LayerTop").size()     != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()    != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agKigyoKensakuSearch<% = xSecond %>_FlagNoSelect = $("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
            agKigyoKensakuSearch<% = xSecond %>_ValueType = $("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
        }
        if ($("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox + "_DataFilterKubun").size() != 0) {
            agKigyoKensakuSearch<% = xSecond %>_DataFilterKubun = $("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox + "_DataFilterKubun").val();
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agKigyoSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeKigyoKensakuSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idKigyoKensakuSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xKensakuFuncSearch = function() {
        if (cfValidateKigyoKensakuSearch<% = xSecond %>()) {
            cfExecuteKigyoKensakuSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xKensakuFuncClear = function() {
        $("#frmKigyoKensakuSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".KigyoKensakuSearchAreaOpener<% = xSecond %>", xKensakuFuncShowLayer);
        $("#idKigyoKensakuSearchArea<% = xSecond %>_btnSearch").on("click", xKensakuFuncSearch);
        $("#idKigyoKensakuSearchArea<% = xSecond %>_btnClear").on("click", xKensakuFuncClear);
    } else {
        if ($(".KigyoKensakuSearchAreaOpener<% = xSecond %>").live) {
            $(".KigyoKensakuSearchAreaOpener<% = xSecond %>").live("click", xKensakuFuncShowLayer);
        }
        if ($("#idKigyoKensakuSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idKigyoKensakuSearchArea<% = xSecond %>_btnSearch").live("click", xKensakuFuncSearch);
        }
        if ($("#idKigyoKensakuSearchArea<% = xSecond %>_btnClear").live) {
            $("#idKigyoKensakuSearchArea<% = xSecond %>_btnClear").live("click", xKensakuFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeKigyoKensakuSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfInitializeKigyoKensakuSearchArea<% = xSecond %>() {
    $("#frmKigyoKensakuSearch<% = xSecond %>").get()[0].reset();
    $("#idKigyoKensakuSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateKigyoKensakuSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfValidateKigyoKensakuSearch<% = xSecond %>() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idKigyoKensakuSearch<% = xSecond %>_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idKigyoKensakuSearch<% = xSecond %>_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idKigyoKensakuSearch<% = xSecond %>_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idKigyoKensakuSearch<% = xSecond %>_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idKigyoKensakuSearch<% = xSecond %>_txtCodeFrom", "idKigyoKensakuSearch<% = xSecond %>_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idKigyoKensakuSearch<% = xSecond %>_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idKigyoKensakuSearch<% = xSecond %>_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteKigyoKensakuSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfExecuteKigyoKensakuSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idKigyoSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agKigyoKensakuSearch<% = xSecond %>_DispMaxCnt = $("#idKigyoKensakuSearch<% = xSecond %>_selDispMaxCnt").val();
        agKigyoKensakuSearch<% = xSecond %>_CodeFrom   = $("#idKigyoKensakuSearch<% = xSecond %>_txtCodeFrom").val();
        agKigyoKensakuSearch<% = xSecond %>_CodeTo     = $("#idKigyoKensakuSearch<% = xSecond %>_txtCodeTo").val();
        agKigyoKensakuSearch<% = xSecond %>_Name       = $("#idKigyoKensakuSearch<% = xSecond %>_txtName").val();
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idKigyoKensakuSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/kigyo_kensaku_tafb80/KigyoSearch_ajax.asp"
          , { strSelectId               : agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , intDispMaxCnt             : agKigyoKensakuSearch<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agKigyoKensakuSearch<% = xSecond %>_FlagNoSelect
            , intValueType              : agKigyoKensakuSearch<% = xSecond %>_ValueType
            , intDataFilterKubun        : agKigyoKensakuSearch<% = xSecond %>_DataFilterKubun
            , strCodeFrom               : agKigyoKensakuSearch<% = xSecond %>_CodeFrom
            , strCodeTo                 : agKigyoKensakuSearch<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agKigyoKensakuSearch<% = xSecond %>_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agKigyoKensakuSearch<% = xSecond %>_Id_SelectBox).val() + "")
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteKigyoKensakuSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteKigyoKensakuSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idKigyoKensakuSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idKigyoKensakuSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_KigyoKensakuSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfOnClickLink_KigyoKensakuSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_KigyoKensakuSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfOnChangeCheckBox_KigyoKensakuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_KigyoKensakuSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
%>
function cfChangeAllCheckbox_KigyoKensakuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idKigyoKensakuSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}


//-->
</script>
<%
End Sub
%>
