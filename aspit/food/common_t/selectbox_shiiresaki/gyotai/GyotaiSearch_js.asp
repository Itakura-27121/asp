<!-- GyotaiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : GyotaiSearch_js.asp
'*  機能概要        : 業態検索レイヤー(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 16.1.8  検索レイヤ追加 by 鈴木
'************************************************************************

Sub csIncludeGyotaiSearchHeader_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeGyotaiSearchHeader_Shiiresaki()
'*  機能概要    : 業態検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 16.1.8  検索レイヤ追加 by 鈴木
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
var agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox    = "idGyotaiSelector";
var agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = "idKigyoSelector";
var agGyotaiSearch<% = xSecond %>_Shiiresaki_ValueType       = "<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>";
var agGyotaiSearch<% = xSecond %>_Shiiresaki_FlagNoSelect    = "1";
var agGyotaiSearch<% = xSecond %>_Shiiresaki_FlgHacchuBunrui = "0";
<%'検索用パラメータ'%>
var agGyotaiSearch<% = xSecond %>_Shiiresaki_DispMaxCnt;
var agGyotaiSearch<% = xSecond %>_Shiiresaki_CodeFrom;
var agGyotaiSearch<% = xSecond %>_Shiiresaki_CodeTo;
var agGyotaiSearch<% = xSecond %>_Shiiresaki_Name;
var agGyotaiSearch<% = xSecond %>_Shiiresaki_SelKigyoCd    = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'業態検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").size() != 0) {
		    agGyotaiSearch<% = xSecond %>_Shiiresaki_ValueType = $("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").val();
		}
		if ($("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").size() != 0) {
		    agGyotaiSearch<% = xSecond %>_Shiiresaki_FlagNoSelect = $("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").val();
		}
		if ($("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagHacchuBunrui").size() != 0) {
		    agGyotaiSearch<% = xSecond %>_Shiiresaki_FlgHacchuBunrui = $("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagHacchuBunrui").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox)) {
		    alert("デバッグモード警告：'" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeGyotaiSearchArea<% = xSecond %>_Shiiresaki();
		cfOpenPopup<% = xSecond %>("idGyotaiSearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
	    if (cfValidateGyotaiSearch<% = xSecond %>_Shiiresaki()) {
	        cfExecuteGyotaiSearch<% = xSecond %>_Shiiresaki(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
	    $("#frmGyotaiSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
	    $(document).on("click", ".GyotaiSearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
	    $(document).on("click", "#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
	    $(document).on("click", "#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
	} else {
		if ($(".GyotaiSearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
		    $(".GyotaiSearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
		}
		if ($("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
		    $("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
		    $("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeGyotaiSearchArea_Shiiresaki
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8  検索レイヤ追加 by 鈴木
'************************************************************************
%>
function cfInitializeGyotaiSearchArea<% = xSecond %>_Shiiresaki() {
    $("#frmGyotaiSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
    $("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateGyotaiSearch_Shiiresaki
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8  検索レイヤ追加 by 鈴木
'************************************************************************
%>
function cfValidateGyotaiSearch<% = xSecond %>_Shiiresaki() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", "idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idGyotaiSearch<% = xSecond %>_Shiiresaki_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idGyotaiSearch<% = xSecond %>_Shiiresaki_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteGyotaiSearch_Shiiresaki
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.1.8  検索レイヤ追加 by 鈴木
'************************************************************************
%>
function cfExecuteGyotaiSearch<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
	    agGyotaiSearch<% = xSecond %>_Shiiresaki_DispMaxCnt = $("#idGyotaiSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt").val();
	    agGyotaiSearch<% = xSecond %>_Shiiresaki_CodeFrom   = $("#idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeFrom").val();
	    agGyotaiSearch<% = xSecond %>_Shiiresaki_CodeTo     = $("#idGyotaiSearch<% = xSecond %>_Shiiresaki_txtCodeTo").val();
	    agGyotaiSearch<% = xSecond %>_Shiiresaki_Name       = $("#idGyotaiSearch<% = xSecond %>_Shiiresaki_txtName").val();
		<%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect != "" && cfIsSingleFormItem(agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect)) {
		    agGyotaiSearch<% = xSecond %>_Shiiresaki_SelKigyoCd = $("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
		(  "../../common_t/selectbox_shiiresaki/gyotai/GyotaiSearch_ajax.asp"
		  , { strSelectId				: agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agGyotaiSearch<% = xSecond %>_Shiiresaki_SelKigyoCd
			, intDispMaxCnt				: agGyotaiSearch<% = xSecond %>_Shiiresaki_DispMaxCnt
			, strCodeFrom				: agGyotaiSearch<% = xSecond %>_Shiiresaki_CodeFrom
			, strCodeTo					: agGyotaiSearch<% = xSecond %>_Shiiresaki_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agGyotaiSearch<% = xSecond %>_Shiiresaki_Name)
			, intFlgNoSelect			: agGyotaiSearch<% = xSecond %>_Shiiresaki_FlagNoSelect
			, intFlgHacchuBunrui		: agGyotaiSearch<% = xSecond %>_Shiiresaki_FlgHacchuBunrui
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agGyotaiSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, intValueType				: agGyotaiSearch<% = xSecond %>_Shiiresaki_ValueType
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteGyotaiSearch<% = xSecond %>_Shiiresaki_CallBack(text, status);}
		);
}
function cfExecuteGyotaiSearch<% = xSecond %>_Shiiresaki_CallBack(text, status) {
    <%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_GyotaiSearch_Shiiresaki
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 16.1.8  検索レイヤ追加 by 鈴木
'************************************************************************
%>
function cfOnClickLink_GyotaiSearch<% = xSecond %>_Shiiresaki(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_GyotaiSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.1.8  検索レイヤ追加 by 鈴木
'************************************************************************
%>
function cfOnChangeCheckBox_GyotaiSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_GyotaiSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.1.8  検索レイヤ追加 by 鈴木
'************************************************************************
%>
function cfChangeAllCheckbox_GyotaiSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idGyotaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
