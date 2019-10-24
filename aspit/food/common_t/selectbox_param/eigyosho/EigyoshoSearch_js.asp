<!-- EigyoshoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : EigyoshoSearch_js.asp
'*  機能概要        : 営業所検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.3.20  新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeEigyoshoSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeEigyoshoSearchHeader_Param()
'*  機能概要    : 営業所検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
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
var agEigyoshoSearch<% = xSecond %>_Id_SelectBox    = "idEigyoshoSelector";
var agEigyoshoSearch<% = xSecond %>_Id_KigyoSelect = "";
var agEigyoshoSearch<% = xSecond %>_Id_TenpoSelect = "";
var agEigyoshoSearch<% = xSecond %>_Id_ShiiresakiSelect = "";
var agEigyoshoSearch<% = xSecond %>_FlagRefineOnlyKigyo = "0";
<%'検索用パラメータ'%>
var agEigyoshoSearch<% = xSecond %>_DispMaxCnt;
var agEigyoshoSearch<% = xSecond %>_CodeFrom;
var agEigyoshoSearch<% = xSecond %>_CodeTo;
var agEigyoshoSearch<% = xSecond %>_Name;
var agEigyoshoSearch<% = xSecond %>_SelKigyoCd = "0";
var agEigyoshoSearch<% = xSecond %>_SelTenpo = "0";
var agEigyoshoSearch<% = xSecond %>_SelShiiresaki = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'営業所検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agEigyoshoSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agEigyoshoSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
			agEigyoshoSearch<% = xSecond %>_Id_TenpoSelect = $("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
		}
		if ($("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_IdShiiresakiSelect").size() != 0) {
			agEigyoshoSearch<% = xSecond %>_Id_ShiiresakiSelect = $("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_IdShiiresakiSelect").val();
		}
		if ($("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_FlagRefineOnlyKigyo").size() != 0) {
			agEigyoshoSearch<% = xSecond %>_FlagRefineOnlyKigyo = $("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "_FlagRefineOnlyKigyo").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agEigyoshoSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeEigyoshoSearchArea<% = xSecond %>_Param();
		cfOpenPopup<% = xSecond %>("idEigyoshoSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateEigyoshoSearch<% = xSecond %>_Param()) {
			cfExecuteEigyoshoSearch<% = xSecond %>_Param(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmEigyoshoSearch<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".EigyoshoSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idEigyoshoSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idEigyoshoSearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".EigyoshoSearchAreaOpener<% = xSecond %>").live) {
			$(".EigyoshoSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idEigyoshoSearchArea<% = xSecond %>_btnSearch").live) {
			$("#idEigyoshoSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idEigyoshoSearchArea<% = xSecond %>_btnClear").live) {
			$("#idEigyoshoSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeEigyoshoSearchArea_Param
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'************************************************************************
%>
function cfInitializeEigyoshoSearchArea<% = xSecond %>_Param() {
	$("#frmEigyoshoSearch<% = xSecond %>").get()[0].reset();
	$("#idEigyoshoSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateEigyoshoSearch_Param
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'************************************************************************
%>
function cfValidateEigyoshoSearch<% = xSecond %>_Param() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idEigyoshoSearch<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idEigyoshoSearch<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idEigyoshoSearch<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idEigyoshoSearch<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idEigyoshoSearch<% = xSecond %>_txtCodeFrom", "idEigyoshoSearch<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idEigyoshoSearch<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idEigyoshoSearch<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteEigyoshoSearch_Param
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'************************************************************************
%>
function cfExecuteEigyoshoSearch<% = xSecond %>_Param(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idEigyoshoSearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agEigyoshoSearch<% = xSecond %>_DispMaxCnt = $("#idEigyoshoSearch<% = xSecond %>_selDispMaxCnt").val();
		agEigyoshoSearch<% = xSecond %>_CodeFrom   = $("#idEigyoshoSearch<% = xSecond %>_txtCodeFrom").val();
		agEigyoshoSearch<% = xSecond %>_CodeTo     = $("#idEigyoshoSearch<% = xSecond %>_txtCodeTo").val();
		agEigyoshoSearch<% = xSecond %>_Name       = $("#idEigyoshoSearch<% = xSecond %>_txtName").val();
		<%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agEigyoshoSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleFormItem(agEigyoshoSearch<% = xSecond %>_Id_KigyoSelect)) {
			agEigyoshoSearch<% = xSecond %>_SelKigyoCd = $("#" + agEigyoshoSearch<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択店舗Index取得（店舗選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agEigyoshoSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleFormItem(agEigyoshoSearch<% = xSecond %>_Id_TenpoSelect)) {
			agEigyoshoSearch<% = xSecond %>_SelTenpo = $("#" + agEigyoshoSearch<% = xSecond %>_Id_TenpoSelect).val();
		}
		<%' 選択仕入先CD取得（仕入先選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agEigyoshoSearch<% = xSecond %>_Id_ShiiresakiSelect != "" && cfIsSingleFormItem(agEigyoshoSearch<% = xSecond %>_Id_ShiiresakiSelect)) {
			agEigyoshoSearch<% = xSecond %>_SelShiiresaki = $("#" + agEigyoshoSearch<% = xSecond %>_Id_ShiiresakiSelect).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idEigyoshoSearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_param/eigyosho/EigyoshoSearch_ajax.asp"
		  , { strSelectId				: agEigyoshoSearch<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agEigyoshoSearch<% = xSecond %>_SelKigyoCd
			, strSelTenpoIndex			: agEigyoshoSearch<% = xSecond %>_SelTenpo
			, strShiiresaki				: agEigyoshoSearch<% = xSecond %>_SelShiiresaki
			, intDispMaxCnt				: agEigyoshoSearch<% = xSecond %>_DispMaxCnt
			, strCodeFrom				: agEigyoshoSearch<% = xSecond %>_CodeFrom
			, strCodeTo					: agEigyoshoSearch<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agEigyoshoSearch<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agEigyoshoSearch<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, intFlagRefineOnlyKigyo	: agEigyoshoSearch<% = xSecond %>_FlagRefineOnlyKigyo
			}
		  , function(text, status) {cfExecuteEigyoshoSearch<% = xSecond %>_Param_CallBack(text, status);}
		);
}
function cfExecuteEigyoshoSearch<% = xSecond %>_Param_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idEigyoshoSearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idEigyoshoSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_EigyoshoSearch_Param
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 営業所がシングルセレクトの場合
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_EigyoshoSearch<% = xSecond %>_Param(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_EigyoshoSearchMultiSelect_Param
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 営業所がマルチセレクトの場合
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_EigyoshoSearchMultiSelect<% = xSecond %>_Param(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_EigyoshoSearchMultiSelect_Param
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 営業所がマルチセレクトの場合
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_EigyoshoSearchMultiSelect<% = xSecond %>_Param(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idEigyoshoSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
