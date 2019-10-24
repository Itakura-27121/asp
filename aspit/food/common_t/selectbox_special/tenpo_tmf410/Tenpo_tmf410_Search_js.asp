<!-- Tenpo_tmf410_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tmf410_Search_js.asp
'*  機能概要        : 店舗検索レイヤー共通Javascript処理
'*  備考            : ★★★★★★★★★★★★★★★★★★★
'*                  : 標準店舗セレクトのRev 13.12.18から分岐
'*                  : 業態CDによる絞り込みを実装した
'*                  : ★★★★★★★★★★★★★★★★★★★
'*  更新履歴        : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeTenpo_tmf410_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpo_tmf410_SearchHeader_Param()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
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
var agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox    = "idTenpoSelector";
var agTenpo_tmf410_Search<% = xSecond %>_Id_KigyoSelect  = "";
var agTenpo_tmf410_Search<% = xSecond %>_Id_BunsekiGroup = "selBunsekiGroup";
<%'検索用パラメータ'%>
var agTenpo_tmf410_Search<% = xSecond %>_DispMaxCnt;
var agTenpo_tmf410_Search<% = xSecond %>_CodeFrom;
var agTenpo_tmf410_Search<% = xSecond %>_CodeTo;
var agTenpo_tmf410_Search<% = xSecond %>_Name;
var agTenpo_tmf410_Search<% = xSecond %>_SelKigyoCd    = "0";
var agTenpo_tmf410_Search<% = xSecond %>_BunsekiGroup  = "0";
var agTenpo_tmf410_Search<% = xSecond %>_FlgTenpoTanka = "9";
var agTenpo_tmf410_Search<% = xSecond %>_GyotaiCd      = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'店舗検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox    = "idTenpoSelector";
		agTenpo_tmf410_Search<% = xSecond %>_Id_KigyoSelect  = "";
		agTenpo_tmf410_Search<% = xSecond %>_Id_BunsekiGroup = "selBunsekiGroup";
		agTenpo_tmf410_Search<% = xSecond %>_FlgTenpoTanka   = "9";
		agTenpo_tmf410_Search<% = xSecond %>_GyotaiCd        = "0";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox + "_FlagTenpoTanka").size() != 0) {
			agTenpo_tmf410_Search<% = xSecond %>_FlgTenpoTanka = $("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox + "_FlagTenpoTanka").val();
		}
		if ($("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox + "_GyotaiCd").size() != 0) {
			agTenpo_tmf410_Search<% = xSecond %>_GyotaiCd = $("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox + "_GyotaiCd").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeTenpo_tmf410_SearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idTenpo_tmf410_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateTenpo_tmf410_Search<% = xSecond %>()) {
			cfExecuteTenpo_tmf410_Search<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmTenpo_tmf410_Search<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".Tenpo_tmf410_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idTenpo_tmf410_SearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idTenpo_tmf410_SearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".Tenpo_tmf410_SearchAreaOpener<% = xSecond %>").live) {
			$(".Tenpo_tmf410_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idTenpo_tmf410_SearchArea<% = xSecond %>_btnSearch").live) {
			$("#idTenpo_tmf410_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idTenpo_tmf410_SearchArea<% = xSecond %>_btnClear").live) {
			$("#idTenpo_tmf410_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpo_tmf410_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeTenpo_tmf410_SearchArea<% = xSecond %>() {
	$("#frmTenpo_tmf410_Search<% = xSecond %>").get()[0].reset();
	$("#idTenpo_tmf410_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpo_tmf410_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function cfValidateTenpo_tmf410_Search<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idTenpo_tmf410_Search<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idTenpo_tmf410_Search<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idTenpo_tmf410_Search<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idTenpo_tmf410_Search<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idTenpo_tmf410_Search<% = xSecond %>_txtCodeFrom", "idTenpo_tmf410_Search<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idTenpo_tmf410_Search<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idTenpo_tmf410_Search<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpo_tmf410_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteTenpo_tmf410_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idTenpo_tmf410_SearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agTenpo_tmf410_Search<% = xSecond %>_DispMaxCnt = $("#idTenpo_tmf410_Search<% = xSecond %>_selDispMaxCnt").val();
		agTenpo_tmf410_Search<% = xSecond %>_CodeFrom   = $("#idTenpo_tmf410_Search<% = xSecond %>_txtCodeFrom").val();
		agTenpo_tmf410_Search<% = xSecond %>_CodeTo     = $("#idTenpo_tmf410_Search<% = xSecond %>_txtCodeTo").val();
		agTenpo_tmf410_Search<% = xSecond %>_Name       = $("#idTenpo_tmf410_Search<% = xSecond %>_txtName").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tmf410_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpo_tmf410_Search<% = xSecond %>_Id_KigyoSelect)) {
			agTenpo_tmf410_Search<% = xSecond %>_SelKigyoCd = $("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択分析グループ取得（分析グループ選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tmf410_Search<% = xSecond %>_Id_BunsekiGroup != "" && cfIsSingleSelectBox(agTenpo_tmf410_Search<% = xSecond %>_Id_BunsekiGroup)) {
			agTenpo_tmf410_Search<% = xSecond %>_BunsekiGroup = $("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_BunsekiGroup).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	var xTenpoKubun = $("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
	if (xTenpoKubun == undefined || xTenpoKubun == "") {
		xTenpoKubun = agSelect_Common_TenpoKubun;
	}
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idTenpo_tmf410_SearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search_ajax.asp"
		  , { strSelectId				: agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: xTenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agTenpo_tmf410_Search<% = xSecond %>_SelKigyoCd
			, intDispMaxCnt				: agTenpo_tmf410_Search<% = xSecond %>_DispMaxCnt
			, strCodeFrom				: agTenpo_tmf410_Search<% = xSecond %>_CodeFrom
			, strCodeTo					: agTenpo_tmf410_Search<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agTenpo_tmf410_Search<% = xSecond %>_Name)
			, strBunsekiGroup			: agTenpo_tmf410_Search<% = xSecond %>_BunsekiGroup
			, intFlgTenpoTanka			: agTenpo_tmf410_Search<% = xSecond %>_FlgTenpoTanka
			, intGyotaiCd				: agTenpo_tmf410_Search<% = xSecond %>_GyotaiCd
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agTenpo_tmf410_Search<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteTenpo_tmf410_Search<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteTenpo_tmf410_Search<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idTenpo_tmf410_SearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idTenpo_tmf410_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Tenpo_tmf410_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_Tenpo_tmf410_Search<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Tenpo_tmf410_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_Tenpo_tmf410_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_Tenpo_tmf410_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_Tenpo_tmf410_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idTenpo_tmf410_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
