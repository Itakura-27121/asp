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
'*                  : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*                  : Rev 18.3.2   「(ID名)_IdChikuSelect」追加に対応 by 鈴木
'************************************************************************

Sub csIncludeTenpoSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpoSearchHeader_Param()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 18.3.2   地区追加対応 by 鈴木
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 0

'■変数（HTMLのID）
Dim xSecond
    xSecond = cfIIf(vblnIsSecond, "Second", "")
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agTenpoSearch<% = xSecond %>_Id_SelectBox;
var agTenpoSearch<% = xSecond %>_Id_KigyoSelect;
var agTenpoSearch<% = xSecond %>_Id_GyotaiSelect;
var agTenpoSearch<% = xSecond %>_Id_ChikuSelect;
var agTenpoSearch<% = xSecond %>_FlagNoSelect;
var agTenpoSearch<% = xSecond %>_ValueTypeGyotai;
var agTenpoSearch<% = xSecond %>_ValueTypeChiku;
var agTenpoSearch<% = xSecond %>_Id_BunsekiGroup;<%'現在、"Id_BunsekiGroup"は指定されていない模様。"selBunsekiGroup"が定義されているのは売上比較分析(tar810)のみ'%>
<%'検索用パラメータ'%>
var agTenpoSearch<% = xSecond %>_DispMaxCnt;
var agTenpoSearch<% = xSecond %>_CodeFrom;
var agTenpoSearch<% = xSecond %>_CodeTo;
var agTenpoSearch<% = xSecond %>_Name;
var agTenpoSearch<% = xSecond %>_SelKigyoCd;
var agTenpoSearch<% = xSecond %>_SelSelGyotai;
var agTenpoSearch<% = xSecond %>_SelSelChiku;
var agTenpoSearch<% = xSecond %>_KigyoDataFilterKubun;
var agTenpoSearch<% = xSecond %>_BunsekiGroup;
var agTenpoSearch<% = xSecond %>_FlgTenpoTanka;
var agTenpoSearch<% = xSecond %>_FlgHacchuBunrui;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'仕入先検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        agTenpoSearch<% = xSecond %>_Id_SelectBox    = "idTenpoSelector";
        agTenpoSearch<% = xSecond %>_Id_KigyoSelect  = "";
        agTenpoSearch<% = xSecond %>_Id_GyotaiSelect = "";
        agTenpoSearch<% = xSecond %>_Id_ChikuSelect = "";
        agTenpoSearch<% = xSecond %>_FlagNoSelect    = "0";
        agTenpoSearch<% = xSecond %>_ValueTypeGyotai = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
        agTenpoSearch<% = xSecond %>_ValueTypeChiku = "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>";
        agTenpoSearch<% = xSecond %>_Id_BunsekiGroup = "selBunsekiGroup";
        agTenpoSearch<% = xSecond %>_FlgTenpoTanka = "9";
        agTenpoSearch<% = xSecond %>_FlgHacchuBunrui = "0";
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpoSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agTenpoSearch<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_BunsekiGroup").size() != 0) {agTenpoSearch<% = xSecond %>_Id_BunsekiGroup = $(this).children(".Id_BunsekiGroup").val();}
        if ($(this).children(".FlgTenpoTanka").size()   != 0) {agTenpoSearch<% = xSecond %>_FlgTenpoTanka   = $(this).children(".FlgTenpoTanka").val();}
        if ($(this).children(".FlgHacchuBunrui").size() != 0) {agTenpoSearch<% = xSecond %>_FlgHacchuBunrui = $(this).children(".FlgHacchuBunrui").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agTenpoSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").size() != 0) {
            agTenpoSearch<% = xSecond %>_Id_GyotaiSelect = $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").val();
        }
        if ($("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdChikuSelect").size() != 0) {
            agTenpoSearch<% = xSecond %>_Id_ChikuSelect = $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdChikuSelect").val();
        }
        if ($("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agTenpoSearch<% = xSecond %>_FlagNoSelect = $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agTenpoSearch<% = xSecond %>_Id_GyotaiSelect + "_ValueType").size() != 0) {
            agTenpoSearch<% = xSecond %>_ValueTypeGyotai = $("#" + agTenpoSearch<% = xSecond %>_Id_GyotaiSelect + "_ValueType").val();
        }
        if ($("#" + agTenpoSearch<% = xSecond %>_Id_ChikuSelect + "_ValueType").size() != 0) {
            agTenpoSearch<% = xSecond %>_ValueTypeChiku = $("#" + agTenpoSearch<% = xSecond %>_Id_ChikuSelect + "_ValueType").val();
        }
        if (agTenpoSearch<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agTenpoSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpoSearch<% = xSecond %>_Id_KigyoSelect))) {
                agTenpoSearch<% = xSecond %>_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agTenpoSearch<% = xSecond %>_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeTenpoSearchArea<% = xSecond %>();
        cfOpenPopup<% = xSecond %>("idTenpoSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateTenpoSearch<% = xSecond %>()) {
            cfExecuteTenpoSearch<% = xSecond %>(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmTenpoSearch<% = xSecond %>").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".TenpoSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $("#idTenpoSearchArea<% = xSecond %>_btnSearch").on("click", xFuncSearch);
        $("#idTenpoSearchArea<% = xSecond %>_btnClear").on("click", xFuncClear);
    } else {
        if ($(".TenpoSearchAreaOpener<% = xSecond %>").live) {
            $(".TenpoSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idTenpoSearchArea<% = xSecond %>_btnSearch").live) {
            $("#idTenpoSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idTenpoSearchArea<% = xSecond %>_btnClear").live) {
            $("#idTenpoSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpoSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeTenpoSearchArea<% = xSecond %>() {
    $("#frmTenpoSearch<% = xSecond %>").get()[0].reset();
    $("#idTenpoSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpoSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfValidateTenpoSearch<% = xSecond %>() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idTenpoSearch<% = xSecond %>_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idTenpoSearch<% = xSecond %>_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idTenpoSearch<% = xSecond %>_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idTenpoSearch<% = xSecond %>_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idTenpoSearch<% = xSecond %>_txtCodeFrom", "idTenpoSearch<% = xSecond %>_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idTenpoSearch<% = xSecond %>_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idTenpoSearch<% = xSecond %>_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpoSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 18.3.2   地区追加対応 by 鈴木
'************************************************************************
%>
function cfExecuteTenpoSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idTenpoSearchArea<% = xSecond %> image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agTenpoSearch<% = xSecond %>_DispMaxCnt = $("#idTenpoSearch<% = xSecond %>_selDispMaxCnt").val();
        agTenpoSearch<% = xSecond %>_CodeFrom   = $("#idTenpoSearch<% = xSecond %>_txtCodeFrom").val();
        agTenpoSearch<% = xSecond %>_CodeTo     = $("#idTenpoSearch<% = xSecond %>_txtCodeTo").val();
        agTenpoSearch<% = xSecond %>_Name       = $("#idTenpoSearch<% = xSecond %>_txtName").val();
        agTenpoSearch<% = xSecond %>_SelKigyoCd = "0";
        agTenpoSearch<% = xSecond %>_KigyoDataFilterKubun = "<% = G_CON_KIGYO_DATA_FILTER_NONE %>";
        agTenpoSearch<% = xSecond %>_SelSelGyotai = "0";
        agTenpoSearch<% = xSecond %>_SelSelChiku = "0";
        agTenpoSearch<% = xSecond %>_BunsekiGroup = "0";
        <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
        if (agTenpoSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpoSearch<% = xSecond %>_Id_KigyoSelect)) {
            agTenpoSearch<% = xSecond %>_SelKigyoCd = $("#" + agTenpoSearch<% = xSecond %>_Id_KigyoSelect).val();
        }
        if ($("#" + agTenpoSearch<% = xSecond %>_Id_KigyoSelect + "_DataFilterKubun").size() != 0) {
            agTenpoSearch<% = xSecond %>_KigyoDataFilterKubun = $("#" + agTenpoSearch<% = xSecond %>_Id_KigyoSelect + "_DataFilterKubun").val();
        }
        <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
        if (agTenpoSearch<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agTenpoSearch<% = xSecond %>_Id_GyotaiSelect)) {
            agTenpoSearch<% = xSecond %>_SelSelGyotai = $("#" + agTenpoSearch<% = xSecond %>_Id_GyotaiSelect).val();
            switch (agTenpoSearch<% = xSecond %>_ValueTypeGyotai) {
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
                break;
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
                if (agTenpoSearch<% = xSecond %>_SelSelGyotai.length >= 8) {
                    agTenpoSearch<% = xSecond %>_SelSelGyotai = agTenpoSearch<% = xSecond %>_SelSelGyotai.substring(8) - 0;
                }
                break;
            }
        }
        <%' 選択地区CD取得（地区選択(シングルセレクト)が存在する場合） '%>
        if (agTenpoSearch<% = xSecond %>_Id_ChikuSelect != "" && cfIsSingleSelectBox(agTenpoSearch<% = xSecond %>_Id_ChikuSelect)) {
            agTenpoSearch<% = xSecond %>_SelSelChiku = $("#" + agTenpoSearch<% = xSecond %>_Id_ChikuSelect).val();
            switch (agTenpoSearch<% = xSecond %>_ValueTypeChiku) {
                case "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>":
                    break;
                case "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU %>":
                    if (agTenpoSearch<% = xSecond %>_SelSelChiku.length >= 8) {
                        agTenpoSearch<% = xSecond %>_SelSelChiku = agTenpoSearch<% = xSecond %>_SelSelChiku.substring(8) - 0;
                    }
                    break;
            }
        }
        <%' 選択分析グループ取得（分析グループ選択(シングルセレクト)が存在する場合） '%>
        if (agTenpoSearch<% = xSecond %>_Id_BunsekiGroup != "" && cfIsSingleSelectBox(agTenpoSearch<% = xSecond %>_Id_BunsekiGroup)) {
            agTenpoSearch<% = xSecond %>_BunsekiGroup = $("#" + agTenpoSearch<% = xSecond %>_Id_BunsekiGroup).val();
        }
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    var xTenpoKubun = $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
    if (xTenpoKubun == undefined || xTenpoKubun == "") {
        xTenpoKubun = agSelect_Common_TenpoKubun;
    }
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idTenpoSearchArea<% = xSecond %>_MeisaiWrapper").load
        (  "../../common_t/selectbox_param/tenpo/TenpoSearch_ajax.asp"
          , { strSelectId               : agTenpoSearch<% = xSecond %>_Id_SelectBox
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : xTenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : agTenpoSearch<% = xSecond %>_SelKigyoCd
            , strSelGyotai              : agTenpoSearch<% = xSecond %>_SelSelGyotai
            , strSelChiku               : agTenpoSearch<% = xSecond %>_SelSelChiku
            , intKigyoDataFilterKubun   : agTenpoSearch<% = xSecond %>_KigyoDataFilterKubun
            , intDispMaxCnt             : agTenpoSearch<% = xSecond %>_DispMaxCnt
            , intFlgNoSelect            : agTenpoSearch<% = xSecond %>_FlagNoSelect
            , strCodeFrom               : agTenpoSearch<% = xSecond %>_CodeFrom
            , strCodeTo                 : agTenpoSearch<% = xSecond %>_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agTenpoSearch<% = xSecond %>_Name)
            , strBunsekiGroup           : agTenpoSearch<% = xSecond %>_BunsekiGroup
            , intFilterTankaKubun       : agTenpoSearch<% = xSecond %>_FlgTenpoTanka
            , intRequireHacchuBunrui    : agTenpoSearch<% = xSecond %>_FlgHacchuBunrui
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
            , strSelectedVal            : $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox).val() + ""
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteTenpoSearch<% = xSecond %>_CallBack(text, status);}
        );
}
function cfExecuteTenpoSearch<% = xSecond %>_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idTenpoSearchArea<% = xSecond %> image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idTenpoSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
        <% End If %>
        if (window.console) {
            if (window.console.log) {
                window.console.log("cfExecuteTenpoSearch", text);
            }
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_TenpoSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_TenpoSearch<% = xSecond %>(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_TenpoSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.3.17  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_TenpoSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_TenpoSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.3.17  対象外店舗の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_TenpoSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idTenpoSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
