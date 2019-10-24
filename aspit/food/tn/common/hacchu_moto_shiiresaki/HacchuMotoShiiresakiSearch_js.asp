<!-- HacchuMotoShiiresakiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuMotoShiiresakiSearch_js.asp
'*  機能概要        : 発注元仕入先検索レイヤー(仕入先発注用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'************************************************************************

Sub csIncludeHacchuMotoShiiresakiSearchHeader_TN(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuMotoShiiresakiSearchHeader_TN()
'*  機能概要    : 発注元仕入先検索レイヤー用のJavascript定義文を作成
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
var agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox    = "idHacchuMotoShiiresakiSelector";
var agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_ValueType       = "<% = G_CON_HACCHU_MOTO_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>";
<%'検索用パラメータ'%>
var agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_DispMaxCnt;
var agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CodeFrom;
var agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CodeTo;
var agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Name;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'発注元仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTitle = "";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTitle").size()      != 0) {xLayerTitle = $(this).children(".LayerTitle").text();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop   = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft  = $(this).children(".LayerLeft").val();}
		if ($("#" + agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox + "_ValueType").size() != 0) {
			agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_ValueType = $("#" + agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTitle == "")  { xLayerTop  = "発注元仕入先" }
		$(".clsHacchuMotoShiiresakiSearchTitle<% = xSecond %>_TN").text(xLayerTitle + "検索");
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN();
		cfOpenPopup<% = xSecond %>("idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateHacchuMotoShiiresakiSearch<% = xSecond %>_TN()) {
			cfExecuteHacchuMotoShiiresakiSearch<% = xSecond %>_TN(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmHacchuMotoShiiresakiSearch<% = xSecond %>_TN").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".HacchuMotoShiiresakiSearchAreaOpener<% = xSecond %>_TN", xFuncShowLayer);
		$(document).on("click", "#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_btnSearch", xFuncSearch);
		$(document).on("click", "#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_btnClear", xFuncClear);
	} else {
		if ($(".HacchuMotoShiiresakiSearchAreaOpener<% = xSecond %>_TN").live) {
			$(".HacchuMotoShiiresakiSearchAreaOpener<% = xSecond %>_TN").live("click", xFuncShowLayer);
		}
		if ($("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_btnSearch").live) {
			$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_btnClear").live) {
			$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeHacchuMotoShiiresakiSearchArea_TN
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN() {
	$("#frmHacchuMotoShiiresakiSearch<% = xSecond %>_TN").get()[0].reset();
	$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateHacchuMotoShiiresakiSearch_TN
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfValidateHacchuMotoShiiresakiSearch<% = xSecond %>_TN() {
	var $txtCodeFrom = $("#idHacchuMotoShiiresakiSearch<% = xSecond %>_TN_txtCodeFrom");
	var $txtCodeTo   = $("#idHacchuMotoShiiresakiSearch<% = xSecond %>_TN_txtCodeTo");
	var $txtName     = $("#idHacchuMotoShiiresakiSearch<% = xSecond %>_TN_txtName");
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
'*  JS関数名    : cfExecuteHacchuMotoShiiresakiSearch_TN
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteHacchuMotoShiiresakiSearch<% = xSecond %>_TN(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_DispMaxCnt = $("#idHacchuMotoShiiresakiSearch<% = xSecond %>_TN_selDispMaxCnt").val();
		agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CodeFrom   = $("#idHacchuMotoShiiresakiSearch<% = xSecond %>_TN_txtCodeFrom").val();
		agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CodeTo     = $("#idHacchuMotoShiiresakiSearch<% = xSecond %>_TN_txtCodeTo").val();
		agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Name       = $("#idHacchuMotoShiiresakiSearch<% = xSecond %>_TN_txtName").val();
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_MeisaiWrapper").load
		(  "../../tn/common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSearch_ajax.asp"
		  , { strSelectId				: agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intDispMaxCnt				: agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_DispMaxCnt
			, strCodeFrom				: agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CodeFrom
			, strCodeTo					: agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, intValueType				: agHacchuMotoShiiresakiSearch<% = xSecond %>_TN_ValueType
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CallBack(text, status);}
		);
}
function cfExecuteHacchuMotoShiiresakiSearch<% = xSecond %>_TN_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_HacchuMotoShiiresakiSearch_TN
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 発注元仕入先がシングルセレクトの場合
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_HacchuMotoShiiresakiSearch<% = xSecond %>_TN(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_HacchuMotoShiiresakiSearchMultiSelect_TN
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 発注元仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_HacchuMotoShiiresakiSearchMultiSelect<% = xSecond %>_TN(vIdSelect, vFlg, vValue) {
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
'*  JS関数名    : cfChangeAllCheckbox_HacchuMotoShiiresakiSearchMultiSelect_TN
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 発注元仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_HacchuMotoShiiresakiSearchMultiSelect<% = xSecond %>_TN(vIdSelect, vFlg) {
	if (vFlg) {
		$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", true);
		$("#" + vIdSelect).find("option").prop("selected", true);
		$("#idOption0_" + vIdSelect).prop("selected", false);
	} else {
		$("#idHacchuMotoShiiresakiSearchArea<% = xSecond %>_TN_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", false);
		$("#" + vIdSelect).find("option").prop("selected", false);
		$("#idOption0_" + vIdSelect).prop("selected", true);
	}
}
//-->
</script>
<%
End Sub
%>
