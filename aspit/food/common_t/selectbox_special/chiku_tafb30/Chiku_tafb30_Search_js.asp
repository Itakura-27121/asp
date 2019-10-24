<!-- Chiku_tafb30_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Chiku_tafb30_Search_js.asp
'*  機能概要        : 地区検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
'************************************************************************

Sub csIncludeChiku_tafb30_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeChiku_tafb30_SearchHeader_Param()
'*  機能概要    : 地区検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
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
var agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox    = "idChiku_tafb30_Selector";
var agChiku_tafb30_Search<% = xSecond %>_Id_KigyoSelect  = "";
var agChiku_tafb30_Search<% = xSecond %>_ValueType		 = "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>";
var agChiku_tafb30_Search<% = xSecond %>_Id_BunsekiGroup = "selBunsekiGroup";
<%'検索用パラメータ'%>
var agChiku_tafb30_Search<% = xSecond %>_DispMaxCnt;
var agChiku_tafb30_Search<% = xSecond %>_CodeFrom;
var agChiku_tafb30_Search<% = xSecond %>_CodeTo;
var agChiku_tafb30_Search<% = xSecond %>_Name;
var agChiku_tafb30_Search<% = xSecond %>_SelKigyoCd    = "0";
var agChiku_tafb30_Search<% = xSecond %>_SelSelGyotai  = "0";


$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox    = "idChiku_tafb30_Selector";
		agChiku_tafb30_Search<% = xSecond %>_Id_KigyoSelect  = "";
		agChiku_tafb30_Search<% = xSecond %>_ValueType		 = "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agChiku_tafb30_Search<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agChiku_tafb30_Search<% = xSecond %>_Id_KigyoSelect = $("#" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agChiku_tafb30_Search<% = xSecond %>_ValueType = $("#" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeChiku_tafb30_SearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idChiku_tafb30_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateChiku_tafb30_Search<% = xSecond %>()) {
			cfExecuteChiku_tafb30_Search<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmChiku_tafb30_Search<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".Chiku_tafb30_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idChiku_tafb30_SearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idChiku_tafb30_SearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".Chiku_tafb30_SearchAreaOpener<% = xSecond %>").live) {
			$(".Chiku_tafb30_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idChiku_tafb30_SearchArea<% = xSecond %>_btnSearch").live) {
			$("#idChiku_tafb30_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idChiku_tafb30_SearchArea<% = xSecond %>_btnClear").live) {
			$("#idChiku_tafb30_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeChiku_tafb30_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
'************************************************************************
%>
function cfInitializeChiku_tafb30_SearchArea<% = xSecond %>() {
	$("#frmChiku_tafb30_Search<% = xSecond %>").get()[0].reset();
	$("#idChiku_tafb30_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateChiku_tafb30_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
'************************************************************************
%>
function cfValidateChiku_tafb30_Search<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idChiku_tafb30_Search<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idChiku_tafb30_Search<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idChiku_tafb30_Search<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idChiku_tafb30_Search<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idChiku_tafb30_Search<% = xSecond %>_txtCodeFrom", "idChiku_tafb30_Search<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idChiku_tafb30_Search<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idChiku_tafb30_Search<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteChiku_tafb30_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
'************************************************************************
%>
function cfExecuteChiku_tafb30_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idChiku_tafb30_SearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agChiku_tafb30_Search<% = xSecond %>_DispMaxCnt = $("#idChiku_tafb30_Search<% = xSecond %>_selDispMaxCnt").val();
		agChiku_tafb30_Search<% = xSecond %>_CodeFrom   = $("#idChiku_tafb30_Search<% = xSecond %>_txtCodeFrom").val();
		agChiku_tafb30_Search<% = xSecond %>_CodeTo     = $("#idChiku_tafb30_Search<% = xSecond %>_txtCodeTo").val();
		agChiku_tafb30_Search<% = xSecond %>_Name       = $("#idChiku_tafb30_Search<% = xSecond %>_txtName").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agChiku_tafb30_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agChiku_tafb30_Search<% = xSecond %>_Id_KigyoSelect)) {
			agChiku_tafb30_Search<% = xSecond %>_SelKigyoCd = $("#" + agChiku_tafb30_Search<% = xSecond %>_Id_KigyoSelect).val();
		}

	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	var xTenpoKubun = $("#" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
	if (xTenpoKubun == undefined || xTenpoKubun == "") {
		xTenpoKubun = agSelect_Common_TenpoKubun;
	}
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idChiku_tafb30_SearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/chiku_tafb30/Chiku_tafb30_Search_ajax.asp"
		  , { strSelectId				: agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: xTenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agChiku_tafb30_Search<% = xSecond %>_SelKigyoCd
			, intDispMaxCnt				: agChiku_tafb30_Search<% = xSecond %>_DispMaxCnt
			, intValueType				: agChiku_tafb30_Search<% = xSecond %>_ValueType			
			, strCodeFrom				: agChiku_tafb30_Search<% = xSecond %>_CodeFrom
			, strCodeTo					: agChiku_tafb30_Search<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agChiku_tafb30_Search<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agChiku_tafb30_Search<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteChiku_tafb30_Search<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteChiku_tafb30_Search<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idChiku_tafb30_SearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idChiku_tafb30_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Chiku_tafb30_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
'************************************************************************
%>
function cfOnClickLink_Chiku_tafb30_Search<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Chiku_tafb30_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 地区がマルチセレクトの場合
'*  更新履歴    : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
'************************************************************************
%>
function cfOnChangeCheckBox_Chiku_tafb30_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_Chiku_tafb30_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
'************************************************************************
%>
function cfChangeAllCheckbox_Chiku_tafb30_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idChiku_tafb30_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
