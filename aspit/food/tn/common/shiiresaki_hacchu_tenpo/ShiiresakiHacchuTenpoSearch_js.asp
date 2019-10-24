<!-- ShiiresakiHacchuTenpoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuTenpoSearch_js.asp
'*  機能概要        : 仕入先発注店舗検索レイヤー(仕入先発注用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'************************************************************************

Sub csIncludeShiiresakiHacchuTenpoSearchHeader_TN(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresakiHacchuTenpoSearchHeader_TN()
'*  機能概要    : 仕入先発注店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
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
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox    = "idShiiresakiHacchuTenpoSelector";
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_Shiiresaki   = "";
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_KigyoSelect  = "";
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_FlagNoSelect    = "2";
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_RequireEigyosho = "0";
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_ValueType       = "<% = G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE %>";
<%'検索用パラメータ'%>
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_DispMaxCnt;
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CodeFrom;
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CodeTo;
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Name;
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_SelShiiresaki   = "0";
var agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_SelKigyo        = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先発注店舗検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTitle = "";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTitle").size()      != 0) {xLayerTitle = $(this).children(".LayerTitle").text();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop   = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft  = $(this).children(".LayerLeft").val();}
		if ($("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_IdShiiresaki").size() != 0) {
			agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_Shiiresaki = $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_IdShiiresaki").val();
		}
		if ($("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_KigyoSelect = $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_FlagNoSelect").size() != 0) {
			agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_FlagNoSelect = $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_FlagNoSelect").val();
		}
		if ($("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_RequireEigyosho").size() != 0) {
			agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_RequireEigyosho = $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_RequireEigyosho").val();
		}
		if ($("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_ValueType").size() != 0) {
			agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_ValueType = $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTitle == "")  { xLayerTop  = "仕入先発注店舗" }
		$(".clsShiiresakiHacchuTenpoSearchTitle<% = xSecond %>_TN").text(xLayerTitle + "検索");
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN();
		cfOpenPopup<% = xSecond %>("idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateShiiresakiHacchuTenpoSearch<% = xSecond %>_TN()) {
			cfExecuteShiiresakiHacchuTenpoSearch<% = xSecond %>_TN(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmShiiresakiHacchuTenpoSearch<% = xSecond %>_TN").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".ShiiresakiHacchuTenpoSearchAreaOpener<% = xSecond %>_TN", xFuncShowLayer);
		$(document).on("click", "#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_btnSearch", xFuncSearch);
		$(document).on("click", "#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_btnClear", xFuncClear);
	} else {
		if ($(".ShiiresakiHacchuTenpoSearchAreaOpener<% = xSecond %>_TN").live) {
			$(".ShiiresakiHacchuTenpoSearchAreaOpener<% = xSecond %>_TN").live("click", xFuncShowLayer);
		}
		if ($("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_btnSearch").live) {
			$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_btnClear").live) {
			$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeShiiresakiHacchuTenpoSearchArea_TN
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN() {
	$("#frmShiiresakiHacchuTenpoSearch<% = xSecond %>_TN").get()[0].reset();
	$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateShiiresakiHacchuTenpoSearch_TN
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfValidateShiiresakiHacchuTenpoSearch<% = xSecond %>_TN() {
	var $txtCodeFrom = $("#idShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_txtCodeFrom");
	var $txtCodeTo   = $("#idShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_txtCodeTo");
	var $txtName     = $("#idShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_txtName");
	<%'コード(From)・検証 '%>
	cfValidateSQL_jQueryObj($txtCodeFrom);
	cfConvertToHankaku_jQueryObj($txtCodeFrom);
	if (!cfValidateIsSyokuzaiCd_jQueryObj($txtCodeFrom,"",true)) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($txtCodeFrom,20)) {
		return;
	}
	<%'コード(To)・検証 '%>
	cfValidateSQL_jQueryObj($txtCodeTo);
	cfConvertToHankaku_jQueryObj($txtCodeTo);
	if (!cfValidateIsSyokuzaiCd_jQueryObj($txtCodeTo,"",true)) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($txtCodeTo,20)) {
		return;
	}
	<%'コード(From・To)・大小比較 '%>
	if (!cfValidateNumCompare_jQueryObj($txtCodeFrom, $txtCodeTo)) {
		return false;
	}
	<%'名称・検証 '%>
	cfValidateSQL_jQueryObj($txtName);
	if (!cfValidateZenkakuLength_jQueryObj($txtName,50)) {
		return;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteShiiresakiHacchuTenpoSearch_TN
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteShiiresakiHacchuTenpoSearch<% = xSecond %>_TN(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_DispMaxCnt = $("#idShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_selDispMaxCnt").val();
		agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CodeFrom   = $("#idShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_txtCodeFrom").val();
		agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CodeTo     = $("#idShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_txtCodeTo").val();
		agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Name       = $("#idShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_txtName").val();
		<%' 選択発注元仕入先CD取得（発注元仕入先選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_Shiiresaki != "" && cfIsSingleFormItem(agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_Shiiresaki)) {
			agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_SelShiiresaki = $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_Shiiresaki).val();
		}
		<%' 選択仕入先発注企業CD取得（仕入先発注企業選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_KigyoSelect != "" && cfIsSingleFormItem(agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_KigyoSelect)) {
			agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_SelKigyo = $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_KigyoSelect).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_MeisaiWrapper").load
		(  "../../tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch_ajax.asp"
		  , { strSelectId				: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: (agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_RequireEigyosho > 0 ? agSelect_Common_LogonEigyoshoCd : -1)
			, strShiiresaki				: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_SelShiiresaki
			, strKigyo					: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_SelKigyo
			, intFlgNoSelect			: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_FlagNoSelect
			, intDispMaxCnt				: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_DispMaxCnt
			, strCodeFrom				: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CodeFrom
			, strCodeTo					: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, intValueType				: agShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_ValueType
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CallBack(text, status);}
		);
}
function cfExecuteShiiresakiHacchuTenpoSearch<% = xSecond %>_TN_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_ShiiresakiHacchuTenpoSearch_TN
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 仕入先発注店舗がシングルセレクトの場合
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_ShiiresakiHacchuTenpoSearch<% = xSecond %>_TN(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_ShiiresakiHacchuTenpoSearchMultiSelect_TN
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 仕入先発注店舗がマルチセレクトの場合
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_ShiiresakiHacchuTenpoSearchMultiSelect<% = xSecond %>_TN(vIdSelect, vFlg, vValue) {
	if (vFlg) {
		$("#" + vIdSelect).find("option[value='" + vValue + "']").prop("selected", true);
		$("#idOption0_" + vIdSelect).prop("selected", false);
	} else {
		$("#" + vIdSelect).find("option[value='" + vValue + "']").prop("selected", false);
		if ($("#" + vIdSelect).val() == null) {
			$("#idOption0_" + vIdSelect).prop("selected", true);
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_ShiiresakiHacchuTenpoSearchMultiSelect_TN
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 仕入先発注店舗がマルチセレクトの場合
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_ShiiresakiHacchuTenpoSearchMultiSelect<% = xSecond %>_TN(vIdSelect, vFlg) {
	if (vFlg) {
		$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", true);
		$("#" + vIdSelect).find("option").prop("selected", true);
		$("#idOption0_" + vIdSelect).prop("selected", false);
	} else {
		$("#idShiiresakiHacchuTenpoSearchArea<% = xSecond %>_TN_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", false);
		$("#" + vIdSelect).find("option").prop("selected", false);
		$("#idOption0_" + vIdSelect).prop("selected", true);
	}
}
//-->
</script>
<%
End Sub
%>
