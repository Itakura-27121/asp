<!-- BumonSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : BumonSearch_js.asp
'*  機能概要        : 部門検索レイヤーJavascript処理
'*  備考            : tmfd90専用機能
'*  更新履歴        : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

Sub csIncludeBumonSearchHeader_Param(ByVal vblnDebugMode, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Sub csIncludeBumonSearchHeader_Param()
'*  機能概要    : 部門検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnDebugMode : デバッグモードフラグ
'*              : ByVal vstrLogName   : ログファイル名
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000
    
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
let agBumonSearchSecond_Id_SelectBox;
let agBumonSearchSecond_Id_KigyoSelect;
let agBumonSearchSecond_Id_TenpoSelect;
let agBumonSearchSecond_FlagNoSelect;
let agBumonSearchSecond_EnableNoConfig;
let agBumonSearchSecond_NoDataToNoConfig;

<%'検索用パラメータ'%>
let agBumonSearchSecond_DispMaxCnt;
let agBumonSearchSecond_CodeFrom;
let agBumonSearchSecond_CodeTo;
let agBumonSearchSecond_Name;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'部門検索レイヤ表示処理の定義'%>
    let xFuncShowLayer = function() {
        agBumonSearchSecond_Id_SelectBox       = "idBumonSelector";
        agBumonSearchSecond_Id_KigyoSelect     = "";
        agBumonSearchSecond_Id_TenpoSelect     = "";
        agBumonSearchSecond_FlagNoSelect       = "0";
        agBumonSearchSecond_EnableNoConfig     = "0";
        agBumonSearchSecond_NoDataToNoConfig   = "0";
        let xLayerTop  = undefined;    <%' 検索レイヤーのTOP位置 '%>
        let xLayerLeft = undefined;    <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_SelectBox").size()    != 0) {agBumonSearchSecond_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        if ($(this).children(".Id_KigyoSelect").size()  != 0) {agBumonSearchSecond_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
        if ($(this).children(".Id_TenpoSelect").size()  != 0) {agBumonSearchSecond_Id_TenpoSelect  = $(this).children(".Id_TenpoSelect").val();}
        if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if ($("#" + agBumonSearchSecond_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
            agBumonSearchSecond_Id_KigyoSelect = $("#" + agBumonSearchSecond_Id_SelectBox + "_IdKigyoSelect").val();
        }
        if ($("#" + agBumonSearchSecond_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
            agBumonSearchSecond_Id_TenpoSelect = $("#" + agBumonSearchSecond_Id_SelectBox + "_IdTenpoSelect").val();
        }        
        if ($("#" + agBumonSearchSecond_Id_SelectBox + "_FlagNoSelect").size() != 0) {
            agBumonSearchSecond_FlagNoSelect = $("#" + agBumonSearchSecond_Id_SelectBox + "_FlagNoSelect").val();
        }
        if ($("#" + agBumonSearchSecond_Id_SelectBox + "_EnableNoConfig").size() != 0) {
            agBumonSearchSecond_EnableNoConfig = $("#" + agBumonSearchSecond_Id_SelectBox + "_EnableNoConfig").val();
        }
        if ($("#" + agBumonSearchSecond_Id_SelectBox + "_NoDataToNoConfig").size() != 0) {
            agBumonSearchSecond_NoDataToNoConfig = $("#" + agBumonSearchSecond_Id_SelectBox + "_NoDataToNoConfig").val();
        }
        if (agBumonSearchSecond_FlagNoSelect == "2") {
            if (!(agBumonSearchSecond_Id_TenpoSelect != "" && cfIsSingleSelectBox(agBumonSearchSecond_Id_TenpoSelect))) {
                agBumonSearchSecond_FlagNoSelect = "1";
            }
        }
        <% If vblnDebugMode Then %>
        if (!cfIsSelectBox(agBumonSearchSecond_Id_SelectBox)) {
            alert("デバッグモード警告：'" + agBumonSearchSecond_Id_SelectBox + "'がセレクトボックスでありません");
            return;
        }
        <% End If %>
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeBumonSearchAreaSecond();
        cfOpenPopupSecond("idBumonSearchAreaSecond", xLayerTop, xLayerLeft);
        cfSetTenpoName_BumonSearchSecond(agBumonSearchSecond_Id_TenpoSelect);
    };
    <%'検索ボタン押下時処理の定義'%>
    let xFuncSearch = function() {
        if (cfValidateBumonSearchSecond()) {
            cfExecuteBumonSearchSecond(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    let xFuncClear = function() {
        $("#frmBumonSearchSecond").get()[0].reset();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("click", ".BumonSearchAreaOpenerSecond", xFuncShowLayer);
        $("#idBumonSearchAreaSecond_btnSearch").on("click", xFuncSearch);
        $("#idBumonSearchAreaSecond_btnClear").on("click", xFuncClear);
    } else {
        if ($(".BumonSearchAreaOpenerSecond").live) {
            $(".BumonSearchAreaOpenerSecond").live("click", xFuncShowLayer);
        }
        if ($("#idBumonSearchAreaSecond_btnSearch").live) {
            $("#idBumonSearchAreaSecond_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idBumonSearchAreaSecond_btnClear").live) {
            $("#idBumonSearchAreaSecond_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeBumonSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function cfInitializeBumonSearchAreaSecond() {
    $("#frmBumonSearchSecond").get()[0].reset();
    $("#idBumonSearchAreaSecond_MeisaiWrapper").html("");
    if (!cfIsSingleSelectBox(agBumonSearchSecond_Id_TenpoSelect)) {
        $("#idBumonSearchSecond_trTenpoSelect").css("display","none");
    }
    if (cfIsSingleSelectBox(agBumonSearchSecond_Id_TenpoSelect) && agBumonSearchSecond_Id_TenpoSelect == "") {
        $("#idBumonSearchSecond_trTenpoSelect").css("display","none");
    }
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateBumonSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function cfValidateBumonSearchSecond() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idBumonSearchSecond_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idBumonSearchSecond_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idBumonSearchSecond_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idBumonSearchSecond_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idBumonSearchSecond_txtCodeFrom", "idBumonSearchSecond_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idBumonSearchSecond_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idBumonSearchSecond_txtName", 30)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteBumonSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function cfExecuteBumonSearchSecond(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idBumonSearchAreaSecond image").prop("disabled", true);
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agBumonSearchSecond_DispMaxCnt = $("#idBumonSearchSecond_selDispMaxCnt").val();
        agBumonSearchSecond_CodeFrom   = $("#idBumonSearchSecond_txtCodeFrom").val();
        agBumonSearchSecond_CodeTo     = $("#idBumonSearchSecond_txtCodeTo").val();
        agBumonSearchSecond_Name       = $("#idBumonSearchSecond_txtName").val();
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idBumonSearchAreaSecond_MeisaiWrapper").load
        (  "../tmfd90/bumon/BumonSearch_ajax.asp"
          , { strSelectId               : "idBumonSelector"
            , intMstReferType           : $("#idSelect_Common_MstReferType").val()
            , lngLogonShiiresakiCd      : $("#idSelect_Common_LogonShiiresakiCd").val()
            , intTenpoKubun             : $("#idSelect_Common_TenpoKubun").val()
            , strKitenDay               : $("#idSelect_Common_KitenDay").val()
            , lngSelKigyoCd             : $("#idKigyoSelector option:selected").val()
            , strSelTenpo               : $("#idTenpoSelector option:selected").val()
            , intDispMaxCnt             : agBumonSearchSecond_DispMaxCnt
            , intFlgNoSelect            : agBumonSearchSecond_FlagNoSelect
            , intNoDataToNoConfig       : agBumonSearchSecond_NoDataToNoConfig
            , strCodeFrom               : agBumonSearchSecond_CodeFrom
            , strCodeTo                 : agBumonSearchSecond_CodeTo
            , strName                   : agSelect_Common_Func_EscapeSJIS(agBumonSearchSecond_Name)
            , intPageHoukou             : vPageHoukou
            , lngRcdNumber              : vRcdNumber
            , strSelectedVal            : agSelect_Common_Func_EscapeSJIS($("#" + agBumonSearchSecond_Id_SelectBox).val() + "")
            , strSecond                 : "Second"
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , strLogName                : "<% = vstrLogName %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfExecuteBumonSearchSecond_CallBack(text, status);}
        );
}
function cfExecuteBumonSearchSecond_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }
    <%' 待ち画像非表示 '%>
    agSelect_Common_Func_AjaxWaitHide();
    if (status == "success") {
        <%' コマンドボタンの使用不可解除 '%>
        $("#idBumonSearchAreaSecond image").prop("disabled", false);
        <%' 画面サイズを設定 '%>
        csSetPopupSize();
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("#idBumonSearchAreaSecond_MeisaiWrapper").html(text);
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_BumonSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function cfOnClickLink_BumonSearchSecond(vIdSelect, vIndex) {
    $("#" + vIdSelect).val(vIndex);
    $("#" + vIdSelect).trigger("change");
    cfClosePopupSecond();
}

<%
'************************************************************************
'*  JS関数名    : cfSetTenpoName_BumonSearch
'*  機能概要    : 選択店舗名表示処理
'*  引数        : vId_TenpoSelect : 店舗セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function cfSetTenpoName_BumonSearchSecond(vId_TenpoSelect) {
    let xTenpoName = "";
    let xValueList = $("#" + vId_TenpoSelect).val();
    if (xValueList == undefined) {
        xTenpoName = "<%=Session("BrcName") %>";
    } else {
        if (xValueList[0] == "0") {
            xTenpoName = "選択無し";
        } else {
            if (xValueList instanceof Array) {
                xTenpoName = $("#" + vId_TenpoSelect + " [value='" + xValueList[0] + "']").text() + "　他" + (xValueList.length - 1) + "店舗";                
            } else {
                xTenpoName = $("#" + vId_TenpoSelect + " [value='" + xValueList + "']").text();
            }
        }
    }
    $("#idBumonSearchSecond_lblTenpoSelect").text(xTenpoName);
}

//-->
</script>
<%
End Sub
%>
