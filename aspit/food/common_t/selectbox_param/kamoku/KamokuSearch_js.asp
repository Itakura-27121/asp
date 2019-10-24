<!-- KamokuSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : KamokuSearch_js.asp
'*  機能概要        : 科目検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.12.8   新規作成 by 末永
'*                  : Rev 15.2.2   いろいろ考慮漏れバグ改修 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeKamokuSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKamokuSearchHeader_Param()
'*  機能概要    : 科目検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.2.2   いろいろ考慮漏れバグ改修 by 吉村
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
var agKamokuSearch<% = xSecond %>_Id_SelectBox      = "idKamokuSelector";
var agKamokuSearch<% = xSecond %>_Id_KigyoSelect    = "";
var agKamokuSearch<% = xSecond %>_ValueType         = "<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE %>";
var agKamokuSearch<% = xSecond %>_SummaryKubun      = "9";
var agKamokuSearch<% = xSecond %>_CostKubun         = "9";
var agKamokuSearch<% = xSecond %>_DisplayGyomuKubun = "";

<%'検索用パラメータ'%>
var agKamokuSearch<% = xSecond %>_DispMaxCnt;
var agKamokuSearch<% = xSecond %>_CodeFrom;
var agKamokuSearch<% = xSecond %>_CodeTo;
var agKamokuSearch<% = xSecond %>_Name;
var agKamokuSearch<% = xSecond %>_SelKigyoCd    = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agKamokuSearch<% = xSecond %>_Id_SelectBox      = "idKamokuSelector";
		agKamokuSearch<% = xSecond %>_Id_KigyoSelect    = "";
		agKamokuSearch<% = xSecond %>_ValueType         = "<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE %>";
		agKamokuSearch<% = xSecond %>_SummaryKubun      = "9";
		agKamokuSearch<% = xSecond %>_CostKubun         = "9";
		agKamokuSearch<% = xSecond %>_DisplayGyomuKubun = "";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agKamokuSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agKamokuSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agKamokuSearch<% = xSecond %>_ValueType = $("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
		if ($("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_SummaryKubun").size() != 0) {
			agKamokuSearch<% = xSecond %>_SummaryKubun = $("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_SummaryKubun").val();
		}
		if ($("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_CostKubun").size() != 0) {
			agKamokuSearch<% = xSecond %>_CostKubun = $("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_CostKubun").val();
		}
		if ($("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_DisplayGyomuKubun").size() != 0) {
			agKamokuSearch<% = xSecond %>_DisplayGyomuKubun = $("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "_DisplayGyomuKubun").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agKamokuSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agKamokuSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeKamokuSearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idKamokuSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateKamokuSearch<% = xSecond %>()) {
			cfExecuteKamokuSearch<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmKamokuSearch<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".KamokuSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idKamokuSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idKamokuSearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".KamokuSearchAreaOpener<% = xSecond %>").live) {
			$(".KamokuSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idKamokuSearchArea<% = xSecond %>_btnSearch").live) {
			$("#idKamokuSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idKamokuSearchArea<% = xSecond %>_btnClear").live) {
			$("#idKamokuSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeKamokuSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfInitializeKamokuSearchArea<% = xSecond %>() {
	$("#frmKamokuSearch<% = xSecond %>").get()[0].reset();
	$("#idKamokuSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateKamokuSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfValidateKamokuSearch<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idKamokuSearch<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idKamokuSearch<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idKamokuSearch<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idKamokuSearch<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idKamokuSearch<% = xSecond %>_txtCodeFrom", "idKamokuSearch<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idKamokuSearch<% = xSecond %>_txtName");
	<%'文字数チェック(20byte) '%>
	if (!cfValidateZenkakuLength_ById("idKamokuSearch<% = xSecond %>_txtName", 20)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteKamokuSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.2.2   いろいろ考慮漏れバグ改修 by 吉村
'************************************************************************
%>
function cfExecuteKamokuSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idKamokuSearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agKamokuSearch<% = xSecond %>_DispMaxCnt = $("#idKamokuSearch<% = xSecond %>_selDispMaxCnt").val();
		agKamokuSearch<% = xSecond %>_CodeFrom   = $("#idKamokuSearch<% = xSecond %>_txtCodeFrom").val();
		agKamokuSearch<% = xSecond %>_CodeTo     = $("#idKamokuSearch<% = xSecond %>_txtCodeTo").val();
		agKamokuSearch<% = xSecond %>_Name       = $("#idKamokuSearch<% = xSecond %>_txtName").val();
		agKamokuSearch<% = xSecond %>_SelKigyoCd = "0";
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agKamokuSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agKamokuSearch<% = xSecond %>_Id_KigyoSelect)) {
			agKamokuSearch<% = xSecond %>_SelKigyoCd = $("#" + agKamokuSearch<% = xSecond %>_Id_KigyoSelect).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idKamokuSearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_param/kamoku/KamokuSearch_ajax.asp"
		  , { strSelectId				: agKamokuSearch<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agKamokuSearch<% = xSecond %>_SelKigyoCd
			, intDispMaxCnt				: agKamokuSearch<% = xSecond %>_DispMaxCnt
			, intValueType				: agKamokuSearch<% = xSecond %>_ValueType
			, intSummaryKubun			: agKamokuSearch<% = xSecond %>_SummaryKubun
			, intCostKubun				: agKamokuSearch<% = xSecond %>_CostKubun
			, strDisplayGyomuKubun		: agKamokuSearch<% = xSecond %>_DisplayGyomuKubun
			, strCodeFrom				: agKamokuSearch<% = xSecond %>_CodeFrom
			, strCodeTo					: agKamokuSearch<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agKamokuSearch<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agKamokuSearch<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteKamokuSearch<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteKamokuSearch<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idKamokuSearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idKamokuSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_KamokuSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
function cfOnClickLink_KamokuSearch<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_KamokuSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_KamokuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_KamokuSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_KamokuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idKamokuSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
