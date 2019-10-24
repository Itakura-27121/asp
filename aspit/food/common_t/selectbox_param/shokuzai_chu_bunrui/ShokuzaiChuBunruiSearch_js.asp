<!-- ShokuzaiChuBunruiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : ShokuzaiChuBunruiSearch_js.asp
'*  機能概要        : 食材中分類検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.12.8  新規作成 by 末永
'*                  : Rev 15.2.2   大分類のValueType＝1を加味 by 吉村
'*                  : Rev 15.2.9   「(ID名)_FlagNoSelect」＝2の処理を追加 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.3.16  iPhone対応 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 15.4.14  「IdTenpoSelect」オプションを追加 by 吉村
'************************************************************************

Sub csIncludeChuBunruiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
    Call csIncludeShokuzaiChuBunruiSearchHeader_Param(vblnIsSecond, vblnDebugMode)
End Sub

Sub csIncludeShokuzaiChuBunruiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShokuzaiChuBunruiSearchHeader_Param()
'*  機能概要    : 食材中分類検索レイヤー用のJavascript定義文を作成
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
var agChuBunruiSearch<% = xSecond %>_Id_SelectBox;
var agChuBunruiSearch<% = xSecond %>_Id_KigyoSelect;
var agChuBunruiSearch<% = xSecond %>_Id_TenpoSelect;
var agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui;
var agChuBunruiSearch<% = xSecond %>_FlagNoSelect;
var agChuBunruiSearch<% = xSecond %>_ValueType;

<%'検索用パラメータ'%>
var agChuBunruiSearch<% = xSecond %>_DispMaxCnt;
var agChuBunruiSearch<% = xSecond %>_CodeFrom;
var agChuBunruiSearch<% = xSecond %>_CodeTo;
var agChuBunruiSearch<% = xSecond %>_Name;
var agChuBunruiSearch<% = xSecond %>_SelKigyoCd;
var agChuBunruiSearch<% = xSecond %>_SelTenpo;
var agChuBunruiSearch<% = xSecond %>_SelDaiBunrui;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agChuBunruiSearch<% = xSecond %>_Id_SelectBox   = "idChuBunruiSelector";
        agChuBunruiSearch<% = xSecond %>_Id_KigyoSelect = "";
        agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui   = "";
        agChuBunruiSearch<% = xSecond %>_FlagNoSelect   = "0";
        agChuBunruiSearch<% = xSecond %>_ValueType      = "<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agChuBunruiSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agChuBunruiSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
            agChuBunruiSearch<% = xSecond %>_Id_TenpoSelect = $("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
        }
        if ($("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdDaiBunrui").size() != 0) {
            agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui = $("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_IdDaiBunrui").val();
        }
        if ($("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agChuBunruiSearch<% = xSecond %>_FlagNoSelect = $("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
            agChuBunruiSearch<% = xSecond %>_ValueType = $("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
        }
        if (agChuBunruiSearch<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui != "" && cfIsSingleSelectBox(agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui))) {
                agChuBunruiSearch<% = xSecond %>_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agChuBunruiSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeChuBunruiSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idChuBunruiSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateChuBunruiSearch<% = xSecond %>()) {
            cfExecuteChuBunruiSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmChuBunruiSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".ChuBunruiSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $("#idChuBunruiSearchArea<% = xSecond %>_btnSearch").on("click", xFuncSearch);
        $("#idChuBunruiSearchArea<% = xSecond %>_btnClear").on("click", xFuncClear);
    } else {
        if ($(".ChuBunruiSearchAreaOpener<% = xSecond %>").live) {
            $(".ChuBunruiSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idChuBunruiSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idChuBunruiSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idChuBunruiSearchArea<% = xSecond %>_btnClear").live) {
            $("#idChuBunruiSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeChuBunruiSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfInitializeChuBunruiSearchArea<% = xSecond %>() {
    $("#frmChuBunruiSearch<% = xSecond %>").get()[0].reset();
    $("#idChuBunruiSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateChuBunruiSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfValidateChuBunruiSearch<% = xSecond %>() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idChuBunruiSearch<% = xSecond %>_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idChuBunruiSearch<% = xSecond %>_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idChuBunruiSearch<% = xSecond %>_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idChuBunruiSearch<% = xSecond %>_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idChuBunruiSearch<% = xSecond %>_txtCodeFrom", "idChuBunruiSearch<% = xSecond %>_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idChuBunruiSearch<% = xSecond %>_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idChuBunruiSearch<% = xSecond %>_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteChuBunruiSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*              : Rev 15.2.2   大分類のValueType＝1を加味 by 吉村
'************************************************************************
%>
function cfExecuteChuBunruiSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idChuBunruiSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agChuBunruiSearch<% = xSecond %>_DispMaxCnt = $("#idChuBunruiSearch<% = xSecond %>_selDispMaxCnt").val();
        agChuBunruiSearch<% = xSecond %>_CodeFrom   = $("#idChuBunruiSearch<% = xSecond %>_txtCodeFrom").val();
        agChuBunruiSearch<% = xSecond %>_CodeTo     = $("#idChuBunruiSearch<% = xSecond %>_txtCodeTo").val();
        agChuBunruiSearch<% = xSecond %>_Name       = $("#idChuBunruiSearch<% = xSecond %>_txtName").val();
        agChuBunruiSearch<% = xSecond %>_SelKigyoCd = "0";
        agChuBunruiSearch<% = xSecond %>_SelTenpo = "0";
        agChuBunruiSearch<% = xSecond %>_SelDaiBunrui = "0";
        <%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） '%>
        if (agChuBunruiSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleFormItem(agChuBunruiSearch<% = xSecond %>_Id_KigyoSelect)) {
            agChuBunruiSearch<% = xSecond %>_SelKigyoCd = $("#" + agChuBunruiSearch<% = xSecond %>_Id_KigyoSelect).val();
        }
        <%' 選択店舗の値取得（SVRの場合で、店舗選択(シングルセレクト)が存在する場合） %>
        if (agSelect_Common_Mode == "<% = G_CON_FC_MODE_SVR %>" && agChuBunruiSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agChuBunruiSearch<% = xSecond %>_Id_TenpoSelect)) {
            agChuBunruiSearch<% = xSecond %>_SelTenpo = $("#" + agChuBunruiSearch<% = xSecond %>_Id_TenpoSelect).val();
        }
        <%' 選択大分類CD取得（大分類選択(単一選択フォームアイテム)が存在する場合） '%>
        if (agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui != "" && cfIsSingleFormItem(agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui)) {
            agChuBunruiSearch<% = xSecond %>_SelDaiBunrui = $("#" + agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui).val();
            if (cfIsSingleSelectBox(agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui)) {
                switch ($("#" + agChuBunruiSearch<% = xSecond %>_Id_DaiBunrui + "_ValueType").val()) {
                case "<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>":
                    break;
                case "<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>":
                    agChuBunruiSearch<% = xSecond %>_SelDaiBunrui = agChuBunruiSearch<% = xSecond %>_SelDaiBunrui.substr(8, 4) - 0;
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
    $("#idChuBunruiSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSearch_ajax.asp"
          , { strSelectId               : agChuBunruiSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agChuBunruiSearch<% = xSecond %>_SelKigyoCd
            , strSelTenpo               : agChuBunruiSearch<% = xSecond %>_SelTenpo
            , strDaiBunrui              : agChuBunruiSearch<% = xSecond %>_SelDaiBunrui
            , intDispMaxCnt             : agChuBunruiSearch<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agChuBunruiSearch<% = xSecond %>_FlagNoSelect
            , intValueType              : agChuBunruiSearch<% = xSecond %>_ValueType
            , strCodeFrom               : agChuBunruiSearch<% = xSecond %>_CodeFrom
            , strCodeTo                 : agChuBunruiSearch<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agChuBunruiSearch<% = xSecond %>_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : $("#" + agChuBunruiSearch<% = xSecond %>_Id_SelectBox).val() + ""
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteChuBunruiSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteChuBunruiSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idChuBunruiSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idChuBunruiSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_ChuBunruiSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfOnClickLink_ChuBunruiSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_ChuBunruiSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_ChuBunruiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_ChuBunruiSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_ChuBunruiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idChuBunruiSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
