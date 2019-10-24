<!-- Tenpo_tafb30_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tafb30_Search_js.asp
'*  機能概要        : 店舗検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeTenpo_tafb30_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpo_tafb30_SearchHeader_Param()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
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
var agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox    = "idTenpo_tafb30_Selector";
var agTenpo_tafb30_Search<% = xSecond %>_Id_KigyoSelect  = "";
var agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect = "";
var agTenpo_tafb30_Search<% = xSecond %>_ValueTypeGyotai = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
var agTenpo_tafb30_Search<% = xSecond %>_Id_BunsekiGroup = "selBunsekiGroup";
<%'検索用パラメータ'%>
var agTenpo_tafb30_Search<% = xSecond %>_DispMaxCnt;
var agTenpo_tafb30_Search<% = xSecond %>_CodeFrom;
var agTenpo_tafb30_Search<% = xSecond %>_CodeTo;
var agTenpo_tafb30_Search<% = xSecond %>_Name;
var agTenpo_tafb30_Search<% = xSecond %>_SelKigyoCd    = "0";
var agTenpo_tafb30_Search<% = xSecond %>_SelSelGyotai  = "0";
var agTenpo_tafb30_Search<% = xSecond %>_BunsekiGroup  = "0";
var agTenpo_tafb30_Search<% = xSecond %>_FlgTenpoTanka = "9";
var agTenpo_tafb30_Search<% = xSecond %>_FlgHacchuBunrui = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox    = "idTenpo_tafb30_Selector";
		agTenpo_tafb30_Search<% = xSecond %>_Id_KigyoSelect  = "";
		agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect  = "";
		agTenpo_tafb30_Search<% = xSecond %>_ValueTypeGyotai = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
		agTenpo_tafb30_Search<% = xSecond %>_Id_BunsekiGroup = "selBunsekiGroup";
		agTenpo_tafb30_Search<% = xSecond %>_FlgTenpoTanka = "9";
		agTenpo_tafb30_Search<% = xSecond %>_FlgHacchuBunrui = "0";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agTenpo_tafb30_Search<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".Id_BunsekiGroup").size() != 0) {agTenpo_tafb30_Search<% = xSecond %>_Id_BunsekiGroup = $(this).children(".Id_BunsekiGroup").val();}
		if ($(this).children(".FlgTenpoTanka").size()   != 0) {agTenpo_tafb30_Search<% = xSecond %>_FlgTenpoTanka   = $(this).children(".FlgTenpoTanka").val();}
		if ($(this).children(".FlgHacchuBunrui").size() != 0) {agTenpo_tafb30_Search<% = xSecond %>_FlgHacchuBunrui = $(this).children(".FlgHacchuBunrui").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agTenpo_tafb30_Search<% = xSecond %>_Id_KigyoSelect = $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").size() != 0) {
			agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect = $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").val();
		}
		if ($("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect + "_ValueType").size() != 0) {
			agTenpo_tafb30_Search<% = xSecond %>_ValueTypeGyotai = $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeTenpo_tafb30_SearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idTenpo_tafb30_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateTenpo_tafb30_Search<% = xSecond %>()) {
			cfExecuteTenpo_tafb30_Search<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmTenpo_tafb30_Search<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".Tenpo_tafb30_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idTenpo_tafb30_SearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idTenpo_tafb30_SearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".Tenpo_tafb30_SearchAreaOpener<% = xSecond %>").live) {
			$(".Tenpo_tafb30_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idTenpo_tafb30_SearchArea<% = xSecond %>_btnSearch").live) {
			$("#idTenpo_tafb30_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idTenpo_tafb30_SearchArea<% = xSecond %>_btnClear").live) {
			$("#idTenpo_tafb30_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpo_tafb30_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'************************************************************************
%>
function cfInitializeTenpo_tafb30_SearchArea<% = xSecond %>() {
	$("#frmTenpo_tafb30_Search<% = xSecond %>").get()[0].reset();
	$("#idTenpo_tafb30_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpo_tafb30_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'************************************************************************
%>
function cfValidateTenpo_tafb30_Search<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idTenpo_tafb30_Search<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idTenpo_tafb30_Search<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idTenpo_tafb30_Search<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idTenpo_tafb30_Search<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idTenpo_tafb30_Search<% = xSecond %>_txtCodeFrom", "idTenpo_tafb30_Search<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idTenpo_tafb30_Search<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idTenpo_tafb30_Search<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpo_tafb30_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'************************************************************************
%>
function cfExecuteTenpo_tafb30_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idTenpo_tafb30_SearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agTenpo_tafb30_Search<% = xSecond %>_DispMaxCnt = $("#idTenpo_tafb30_Search<% = xSecond %>_selDispMaxCnt").val();
		agTenpo_tafb30_Search<% = xSecond %>_CodeFrom   = $("#idTenpo_tafb30_Search<% = xSecond %>_txtCodeFrom").val();
		agTenpo_tafb30_Search<% = xSecond %>_CodeTo     = $("#idTenpo_tafb30_Search<% = xSecond %>_txtCodeTo").val();
		agTenpo_tafb30_Search<% = xSecond %>_Name       = $("#idTenpo_tafb30_Search<% = xSecond %>_txtName").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tafb30_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpo_tafb30_Search<% = xSecond %>_Id_KigyoSelect)) {
			agTenpo_tafb30_Search<% = xSecond %>_SelKigyoCd = $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect)) {
			agTenpo_tafb30_Search<% = xSecond %>_SelSelGyotai = $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_GyotaiSelect).val();
			switch (agTenpo_tafb30_Search<% = xSecond %>_ValueTypeGyotai) {
			case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
				break;
			case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
				if (agTenpo_tafb30_Search<% = xSecond %>_SelSelGyotai.length >= 8) {
					agTenpo_tafb30_Search<% = xSecond %>_SelSelGyotai = agTenpo_tafb30_Search<% = xSecond %>_SelSelGyotai.substring(8) - 0;
				}
				break;
			}
		}
		<%' 選択分析グループ取得（分析グループ選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tafb30_Search<% = xSecond %>_Id_BunsekiGroup != "" && cfIsSingleSelectBox(agTenpo_tafb30_Search<% = xSecond %>_Id_BunsekiGroup)) {
			agTenpo_tafb30_Search<% = xSecond %>_BunsekiGroup = $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_BunsekiGroup).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	var xTenpoKubun = $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
	if (xTenpoKubun == undefined || xTenpoKubun == "") {
		xTenpoKubun = agSelect_Common_TenpoKubun;
	}
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idTenpo_tafb30_SearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/tenpo_tafb30/Tenpo_tafb30_Search_ajax.asp"
		  , { strSelectId				: agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: xTenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agTenpo_tafb30_Search<% = xSecond %>_SelKigyoCd
			, strSelGyotai				: agTenpo_tafb30_Search<% = xSecond %>_SelSelGyotai
			, intDispMaxCnt				: agTenpo_tafb30_Search<% = xSecond %>_DispMaxCnt
			, strCodeFrom				: agTenpo_tafb30_Search<% = xSecond %>_CodeFrom
			, strCodeTo					: agTenpo_tafb30_Search<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agTenpo_tafb30_Search<% = xSecond %>_Name)
			, strBunsekiGroup			: agTenpo_tafb30_Search<% = xSecond %>_BunsekiGroup
			, intFlgTenpoTanka			: agTenpo_tafb30_Search<% = xSecond %>_FlgTenpoTanka
			, intFlgHacchuBunrui		: agTenpo_tafb30_Search<% = xSecond %>_FlgHacchuBunrui
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agTenpo_tafb30_Search<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteTenpo_tafb30_Search<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteTenpo_tafb30_Search<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idTenpo_tafb30_SearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idTenpo_tafb30_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Tenpo_tafb30_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'************************************************************************
%>
function cfOnClickLink_Tenpo_tafb30_Search<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Tenpo_tafb30_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_Tenpo_tafb30_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_Tenpo_tafb30_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_Tenpo_tafb30_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idTenpo_tafb30_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
