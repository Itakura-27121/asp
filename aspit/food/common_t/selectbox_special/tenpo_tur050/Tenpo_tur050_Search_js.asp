<!-- TenpoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoSearch_js.asp
'*  機能概要        : 店舗検索レイヤー(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*                  : Rev 16.12.7  絞込みボタンをなくすなど、全面修正 by 吉村
'*                  : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************

Sub csIncludeTenpo_tur050_SearchHeader_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpo_tur050_SearchHeader_Shiiresaki()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*              : Rev 16.12.7  オプションを削減 by 吉村
'*              : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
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
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox    = "lngTenpo";
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_SelEigyoshoCd;
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_SelKigyoCd;
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_IsChoai;

<%'検索用パラメータ'%>
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_DispMaxCnt;
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CodeFrom;
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CodeTo;
var agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Name;



$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'店舗検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        
        <%' 選択営業所CD取得（営業所(シングルセレクト)が存在する場合） '%>
        var xEigyoshoCd = "0";
        if ($("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdEigyoshoSelect").size() != 0) {
            var xId_EigyoshoSelect = $("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdEigyoshoSelect").val();
            if (xId_EigyoshoSelect != "" && cfIsSingleSelectBox(xId_EigyoshoSelect)) {
                xEigyoshoCd = $("#" + xId_EigyoshoSelect).val();
            }
        }
        agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_SelEigyoshoCd = xEigyoshoCd;
        
        <%' 選択企業CD取得（企業(セレクト)が存在する場合） '%>
        var xKigyoCd = "0"
        if ($("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            var xId_KigyoSelect = $("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdKigyoSelect").val();
            if (xId_KigyoSelect != "" && cfIsSelectBox(xId_KigyoSelect)) {
                xKigyoCd = $("#" + xId_KigyoSelect).val();
                if (xKigyoCd == null) {
                    if ($("#" + xId_KigyoSelect + " option").length > 0) {
                        xKigyoCd = "0"
                    }
                } else {
                    if ($.isArray(xKigyoCd)) {
                        <%'企業CD複数対応するならば「xKigyoCd.join(",");」だが、当面封印'%>
                        if (xKigyoCd.length == 1) {
                            xKigyoCd = xKigyoCd[0];
                        } else {
                            xKigyoCd = "0";
                        }
                    }
                }
            }
        }
        agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_SelKigyoCd = xKigyoCd;

        <%' 帳合先フラグ取得 '%>
        var xIsChoai = "0";
        if ($("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IsChoai").size() != 0) {
            var xIsChoai = $("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IsChoai").val();
        }
        agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_IsChoai = xIsChoai;

        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki();
        cfOpenPopup<% = xSecond %>("idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateTenpo_tur050_Search<% = xSecond %>_Shiiresaki()) {
            cfExecuteTenpo_tur050_Search<% = xSecond %>_Shiiresaki(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmTenpo_tur050_Search<% = xSecond %>_Shiiresaki").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".Tenpo_tur050_SearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
        $(document).on("click", "#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
        $(document).on("click", "#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
    } else {
        if ($(".Tenpo_tur050_SearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
            $(".Tenpo_tur050_SearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
        }
        if ($("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
            $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
            $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpo_tur050_SearchArea_Shiiresaki
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
%>
function cfInitializeTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki() {
    $("#frmTenpo_tur050_Search<% = xSecond %>_Shiiresaki").get()[0].reset();
    $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpo_tur050_Search_Shiiresaki
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
%>
function cfValidateTenpo_tur050_Search<% = xSecond %>_Shiiresaki() {

    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeFrom");
    <%'数値チェック(From) '%>
    if (!cfValidateIsCode_ById("idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeTo");
    <%'数値チェック(To) '%>
    if (!cfValidateIsCode_ById("idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeFrom", "idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpo_tur050_Search_Shiiresaki
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*             : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
%>
function cfExecuteTenpo_tur050_Search<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_DispMaxCnt = $("#idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_selDispMaxCnt").val();
        agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CodeFrom   = $("#idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeFrom").val();
        agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CodeTo     = $("#idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtCodeTo").val();
        agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Name       = $("#idTenpo_tur050_Search<% = xSecond %>_Shiiresaki_txtName").val();
    }
    
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
        (  "../../common_t/selectbox_special/tenpo_tur050/Tenpo_tur050_Search_ajax.asp"
          , { strSelectId               : agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox
            , intMstReferType           : agSelect_Common_MstReferType
            , intFlagMaintenanceOnly    : agSelect_Common_FlagMaintenanceOnly
            , lngLogonShiiresakiCd      : agSelect_Common_LogonShiiresakiCd
            , intLogonEigyoshoCd        : agSelect_Common_LogonEigyoshoCd
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngEigyoshoCd             : agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_SelEigyoshoCd
            , strKigyoCd                : agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_SelKigyoCd
            , intDispMaxCnt             : agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_DispMaxCnt
            , strCodeFrom               : agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CodeFrom
            , strCodeTo                 : agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CodeTo
            , intIsChoai                : agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_IsChoai
            , strName                   : agSelect_Common_Func_EscapeSJIS(agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , blnMultipleFlg            : $("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox).prop("multiple")
            , strSelectedVal            : $("#" + agTenpo_tur050_Search<% = xSecond %>_Shiiresaki_Id_SelectBox).val() + ""
            , strSecond                 : "<% = xSecond %>"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CallBack(text, status);}
        );
}
function cfExecuteTenpo_tur050_Search<% = xSecond %>_Shiiresaki_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Tenpo_tur050_Search_Shiiresaki
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
%>
function cfOnClickLink_Tenpo_tur050_Search<% = xSecond %>_Shiiresaki(vIdSelect, vValue) {
    $("#" + vIdSelect).val(vValue);
    $("#" + vIdSelect).trigger("change");
    cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Tenpo_tur050_SearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
%>
function cfOnChangeCheckBox_Tenpo_tur050_SearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_Tenpo_tur050_SearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
%>
function cfChangeAllCheckbox_Tenpo_tur050_SearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idTenpo_tur050_SearchArea<% = xSecond %>_Shiiresaki_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
