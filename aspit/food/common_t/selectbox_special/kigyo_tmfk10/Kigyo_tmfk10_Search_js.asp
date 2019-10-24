<!-- Kigyo_tmfk10_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Kigyo_tmfk10_Search_js.asp
'*  機能概要        : 企業検索レイヤー共通Javascript処理
'*  備考            : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴        : Rev 15.10.21   新規作成 by 八太
'************************************************************************

Sub csIncludeKigyoSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKigyoSearchHeader_Param()
'*  機能概要    : 企業検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴    : Rev 15.10.21   新規作成 by 八太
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
var agKigyoSearch<% = xSecond %>_Id_SelectBox;
var agKigyoSearch<% = xSecond %>_FlagNoSelect;
var agKigyoSearch<% = xSecond %>_ValueType;
var agKigyoSearch<% = xSecond %>_DataFilterKubun;

<%'検索用パラメータ'%>
var agKigyoSearch<% = xSecond %>_DispMaxCnt;
var agKigyoSearch<% = xSecond %>_CodeFrom;
var agKigyoSearch<% = xSecond %>_CodeTo;
var agKigyoSearch<% = xSecond %>_Name;


$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agKigyoSearch<% = xSecond %>_Id_SelectBox = "idKigyoSelector";
        agKigyoSearch<% = xSecond %>_FlagNoSelect = "0";
        agKigyoSearch<% = xSecond %>_ValueType    = "<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>";
        agKigyoSearch<% = xSecond %>_DataFilterKubun    = "<% = G_CON_KIGYO_DATA_FILTER_NONE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size() != 0) {agKigyoSearch<% = xSecond %>_Id_SelectBox = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".LayerTop").size()     != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()    != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agKigyoSearch<% = xSecond %>_FlagNoSelect = $("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
            agKigyoSearch<% = xSecond %>_ValueType = $("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
        }
        if ($("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "_DataFilterKubun").size() != 0) {
            agKigyoSearch<% = xSecond %>_DataFilterKubun = $("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "_DataFilterKubun").val();
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agKigyoSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agKigyoSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeKigyoSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idKigyoSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateKigyoSearch<% = xSecond %>()) {
            cfExecuteKigyoSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmKigyoSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>

    if ($(document).on) {
        $(document).on("click", ".KigyoSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $("#idKigyoSearchArea<% = xSecond %>_btnSearch").off("click");
        $("#idKigyoSearchArea<% = xSecond %>_btnClear").off("click");
        $("#idKigyoSearchArea<% = xSecond %>_btnSearch").on("click", xFuncSearch);
        $("#idKigyoSearchArea<% = xSecond %>_btnClear").on("click", xFuncClear);
    } else {
        if ($(".KigyoSearchAreaOpener<% = xSecond %>").live) {
            $(".KigyoSearchAreaOpener<% = xSecond %>").die("click");
            $(".KigyoSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idKigyoSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idKigyoSearchArea<% = xSecond %>_btnSearch").die("click");
            $("#idKigyoSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idKigyoSearchArea<% = xSecond %>_btnClear").live) {
            $("#idKigyoSearchArea<% = xSecond %>_btnClear").die("click");
            $("#idKigyoSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeKigyoSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴    : Rev 15.10.21   新規作成 by 八太
'************************************************************************
%>
function cfInitializeKigyoSearchArea<% = xSecond %>() {
    $("#frmKigyoSearch<% = xSecond %>").get()[0].reset();
    $("#idKigyoSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateKigyoSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴    : Rev 15.10.21   新規作成 by 八太
'************************************************************************
%>
function cfValidateKigyoSearch<% = xSecond %>() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idKigyoSearch<% = xSecond %>_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idKigyoSearch<% = xSecond %>_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idKigyoSearch<% = xSecond %>_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idKigyoSearch<% = xSecond %>_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idKigyoSearch<% = xSecond %>_txtCodeFrom", "idKigyoSearch<% = xSecond %>_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idKigyoSearch<% = xSecond %>_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idKigyoSearch<% = xSecond %>_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteKigyoSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴    : Rev 15.10.21   新規作成 by 八太
'************************************************************************
%>
function cfExecuteKigyoSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idKigyoSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agKigyoSearch<% = xSecond %>_DispMaxCnt = $("#idKigyoSearch<% = xSecond %>_selDispMaxCnt").val();
        agKigyoSearch<% = xSecond %>_CodeFrom   = $("#idKigyoSearch<% = xSecond %>_txtCodeFrom").val();
        agKigyoSearch<% = xSecond %>_CodeTo     = $("#idKigyoSearch<% = xSecond %>_txtCodeTo").val();
        agKigyoSearch<% = xSecond %>_Name       = $("#idKigyoSearch<% = xSecond %>_txtName").val();
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idKigyoSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/kigyo_tmfk10/Kigyo_tmfk10_Search_ajax.asp"
          , { strSelectId               : agKigyoSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , intDispMaxCnt             : agKigyoSearch<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agKigyoSearch<% = xSecond %>_FlagNoSelect
            , intValueType              : agKigyoSearch<% = xSecond %>_ValueType
            , intDataFilterKubun        : agKigyoSearch<% = xSecond %>_DataFilterKubun
            , strCodeFrom               : agKigyoSearch<% = xSecond %>_CodeFrom
            , strCodeTo                 : agKigyoSearch<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agKigyoSearch<% = xSecond %>_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agKigyoSearch<% = xSecond %>_Id_SelectBox).val() + "")
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteKigyoSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteKigyoSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idKigyoSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idKigyoSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_KigyoSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*              : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴    : Rev 15.10.21   新規作成 by 八太
'************************************************************************
%>
function cfOnClickLink_KigyoSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_KigyoSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*              : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴    : Rev 15.10.21   新規作成 by 八太
'************************************************************************
%>
function cfOnChangeCheckBox_KigyoSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_KigyoSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*              : 14_039売上ﾃﾞｰﾀ取込設定対応
'*  更新履歴    : Rev 15.10.21   新規作成 by 八太
'************************************************************************
%>
function cfChangeAllCheckbox_KigyoSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idKigyoSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}


//-->
</script>
<%
End Sub
%>
