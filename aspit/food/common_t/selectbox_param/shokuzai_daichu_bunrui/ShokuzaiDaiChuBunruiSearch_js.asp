<!-- ShokuzaiDaiChuBunruiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : ShokuzaiDaiChuBunruiSearch_js.asp
'*  機能概要        : 食材分類検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.12.8  新規作成 by 末永
'*                  : Rev 15.2.2   不要処理除去 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 15.4.14  「IdTenpoSelect」オプションを追加 by 吉村
'************************************************************************

Sub csIncludeDaiChuBunruiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
    Call csIncludeShokuzaiDaiChuBunruiSearchHeader_Param(vblnIsSecond, vblnDebugMode)
End Sub

Sub csIncludeShokuzaiDaiChuBunruiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeDaiChuBunruiSearchHeader_Param()
'*  機能概要    : 食材分類検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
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
var agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox;
var agDaiChuBunruiSearch<% = xSecond %>_Id_KigyoSelect;
var agDaiChuBunruiSearch<% = xSecond %>_Id_TenpoSelect;
var agDaiChuBunruiSearch<% = xSecond %>_ValueType;

<%'検索用パラメータ'%>
var agDaiChuBunruiSearch<% = xSecond %>_DispMaxCnt;
var agDaiChuBunruiSearch<% = xSecond %>_DaiBunruiCodeFrom;
var agDaiChuBunruiSearch<% = xSecond %>_DaiBunruiCodeTo;
var agDaiChuBunruiSearch<% = xSecond %>_ChuBunruiCodeFrom;
var agDaiChuBunruiSearch<% = xSecond %>_ChuBunruiCodeTo;
var agDaiChuBunruiSearch<% = xSecond %>_Name;
var agDaiChuBunruiSearch<% = xSecond %>_SelKigyoCd;
var agDaiChuBunruiSearch<% = xSecond %>_SelTenpo;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox    = "idDaiChuBunruiSelector";
        agDaiChuBunruiSearch<% = xSecond %>_Id_KigyoSelect  = "";
        agDaiChuBunruiSearch<% = xSecond %>_ValueType        = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agDaiChuBunruiSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
            agDaiChuBunruiSearch<% = xSecond %>_Id_TenpoSelect = $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
        }
        if ($("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
            agDaiChuBunruiSearch<% = xSecond %>_ValueType = $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeDaiChuBunruiSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idDaiChuBunruiSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateDaiChuBunruiSearch<% = xSecond %>()) {
            cfExecuteDaiChuBunruiSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmDaiChuBunruiSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".DaiChuBunruiSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $(document).on("click", "#idDaiChuBunruiSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
        $(document).on("click", "#idDaiChuBunruiSearchArea<% = xSecond %>_btnClear", xFuncClear);
    } else {
        if ($(".DaiChuBunruiSearchAreaOpener<% = xSecond %>").live) {
            $(".DaiChuBunruiSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idDaiChuBunruiSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idDaiChuBunruiSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idDaiChuBunruiSearchArea<% = xSecond %>_btnClear").live) {
            $("#idDaiChuBunruiSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeDaiChuBunruiSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfInitializeDaiChuBunruiSearchArea<% = xSecond %>() {
    $("#frmDaiChuBunruiSearch<% = xSecond %>").get()[0].reset();
    $("#idDaiChuBunruiSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateDaiChuBunruiSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfValidateDaiChuBunruiSearch<% = xSecond %>() {
    <%'大分類コードチェック' %>
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeFrom", "idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeTo")) {
        return false;
    }
    
    <%'中分類コードチェック' %>
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeFrom", "idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeTo")) {
        return false;
    }
    
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idDaiChuBunruiSearch<% = xSecond %>_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idDaiChuBunruiSearch<% = xSecond %>_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteDaiChuBunruiSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfExecuteDaiChuBunruiSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idDaiChuBunruiSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agDaiChuBunruiSearch<% = xSecond %>_DispMaxCnt = $("#idDaiChuBunruiSearch<% = xSecond %>_selDispMaxCnt").val();
        agDaiChuBunruiSearch<% = xSecond %>_DaiBunruiCodeFrom = $("#idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeFrom").val();
        agDaiChuBunruiSearch<% = xSecond %>_DaiBunruiCodeTo   = $("#idDaiChuBunruiSearch<% = xSecond %>_txtDaiBunruiCodeTo").val();
        agDaiChuBunruiSearch<% = xSecond %>_ChuBunruiCodeFrom = $("#idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeFrom").val();
        agDaiChuBunruiSearch<% = xSecond %>_ChuBunruiCodeTo   = $("#idDaiChuBunruiSearch<% = xSecond %>_txtChuBunruiCodeTo").val();
        agDaiChuBunruiSearch<% = xSecond %>_Name              = $("#idDaiChuBunruiSearch<% = xSecond %>_txtName").val();
        agDaiChuBunruiSearch<% = xSecond %>_SelKigyoCd   = "0";
        agDaiChuBunruiSearch<% = xSecond %>_SelTenpo     = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agDaiChuBunruiSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agDaiChuBunruiSearch<% = xSecond %>_Id_KigyoSelect)) {
            agDaiChuBunruiSearch<% = xSecond %>_SelKigyoCd = $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_KigyoSelect).val();
        }
        <%' 選択店舗の値取得（SVRの場合で、店舗選択(シングルセレクト)が存在する場合） %>
        if (agSelect_Common_Mode == "<% = G_CON_FC_MODE_SVR %>" && agDaiChuBunruiSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agDaiChuBunruiSearch<% = xSecond %>_Id_TenpoSelect)) {
            agDaiChuBunruiSearch<% = xSecond %>_SelTenpo = $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_TenpoSelect).val();
        }
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    var xTenpoKubun = $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idDaiChuBunruiSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSearch_ajax.asp"
          , { strSelectId               : agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agDaiChuBunruiSearch<% = xSecond %>_SelKigyoCd
            , strSelTenpo               : agDaiChuBunruiSearch<% = xSecond %>_SelTenpo
            , intDispMaxCnt             : agDaiChuBunruiSearch<% = xSecond %>_DispMaxCnt
            , intValueType              : agDaiChuBunruiSearch<% = xSecond %>_ValueType
            , strDaiBunruiCodeFrom      : agDaiChuBunruiSearch<% = xSecond %>_DaiBunruiCodeFrom
            , strDaiBunruiCodeTo        : agDaiChuBunruiSearch<% = xSecond %>_DaiBunruiCodeTo
            , strChuBunruiCodeFrom      : agDaiChuBunruiSearch<% = xSecond %>_ChuBunruiCodeFrom
            , strChuBunruiCodeTo        : agDaiChuBunruiSearch<% = xSecond %>_ChuBunruiCodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agDaiChuBunruiSearch<% = xSecond %>_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : $("#" + agDaiChuBunruiSearch<% = xSecond %>_Id_SelectBox).val() + ""
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteDaiChuBunruiSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteDaiChuBunruiSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idDaiChuBunruiSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idDaiChuBunruiSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_DaiChuBunruiSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfOnClickLink_DaiChuBunruiSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_DaiChuBunruiSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_DaiChuBunruiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_DaiChuBunruiSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_DaiChuBunruiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idDaiChuBunruiSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
