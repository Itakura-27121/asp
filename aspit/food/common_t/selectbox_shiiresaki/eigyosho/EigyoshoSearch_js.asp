<!-- EigyoshoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : EigyoshoSearch_js.asp
'*  機能概要        : 営業所検索レイヤー(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.10.24 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 14.9.24  jQueryのattrを廃止 by 鈴木
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************

Sub csIncludeEigyoshoSearchHeader_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeEigyoshoSearchHeader_Shiiresaki()
'*  機能概要    : 営業所検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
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
var agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox    = "idEigyoshoSelector";
<%'検索用パラメータ'%>
var agEigyoshoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt;
var agEigyoshoSearch<% = xSecond %>_EnableNoConfig;
var agEigyoshoSearch<% = xSecond %>_NoDataToNoConfig;
var agEigyoshoSearch<% = xSecond %>_Shiiresaki_CodeFrom;
var agEigyoshoSearch<% = xSecond %>_Shiiresaki_CodeTo;
var agEigyoshoSearch<% = xSecond %>_Shiiresaki_Name;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'営業所検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
	    agEigyoshoSearch<% = xSecond %>_EnableNoConfig     = "0";
	    agEigyoshoSearch<% = xSecond %>_NoDataToNoConfig     = "0";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if ($("#" + agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_EnableNoConfig").size() != 0) {
		    agEigyoshoSearch<% = xSecond %>_EnableNoConfig = $("#" + agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_EnableNoConfig").val();
		}
		if ($("#" + agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_NoDataToNoConfig").size() != 0) {
		    agEigyoshoSearch<% = xSecond %>_NoDataToNoConfig = $("#" + agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_NoDataToNoConfig").val();
		}
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeEigyoshoSearchArea<% = xSecond %>_Shiiresaki();
		cfOpenPopup<% = xSecond %>("idEigyoshoSearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateEigyoshoSearch<% = xSecond %>_Shiiresaki()) {
			cfExecuteEigyoshoSearch<% = xSecond %>_Shiiresaki(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmEigyoshoSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".EigyoshoSearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
		$(document).on("click", "#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
		$(document).on("click", "#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
	} else {
		if ($(".EigyoshoSearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
			$(".EigyoshoSearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
		}
		if ($("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
			$("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
			$("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeEigyoshoSearchArea_Shiiresaki
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeEigyoshoSearchArea<% = xSecond %>_Shiiresaki() {
	$("#frmEigyoshoSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	$("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateEigyoshoSearch_Shiiresaki
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'************************************************************************
%>
function cfValidateEigyoshoSearch<% = xSecond %>_Shiiresaki() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", "idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteEigyoshoSearch_Shiiresaki
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteEigyoshoSearch<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agEigyoshoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt = $("#idEigyoshoSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt").val();
		agEigyoshoSearch<% = xSecond %>_Shiiresaki_CodeFrom   = $("#idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom").val();
		agEigyoshoSearch<% = xSecond %>_Shiiresaki_CodeTo     = $("#idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeTo").val();
		agEigyoshoSearch<% = xSecond %>_Shiiresaki_Name       = $("#idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtName").val();
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
		(  "../../common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_ajax.asp"
		  , { strSelectId				: agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, intDispMaxCnt				: agEigyoshoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt
			, lngEnableNoConfig			: agEigyoshoSearch<% = xSecond %>_EnableNoConfig
            , lngNoDataToNoConfig       : agEigyoshoSearch<% = xSecond %>_NoDataToNoConfig
			, strCodeFrom				: agEigyoshoSearch<% = xSecond %>_Shiiresaki_CodeFrom
			, strCodeTo					: agEigyoshoSearch<% = xSecond %>_Shiiresaki_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agEigyoshoSearch<% = xSecond %>_Shiiresaki_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agEigyoshoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteEigyoshoSearch<% = xSecond %>_Shiiresaki_CallBack(text, status);}
		);
}
function cfExecuteEigyoshoSearch<% = xSecond %>_Shiiresaki_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_EigyoshoSearch_Shiiresaki
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 営業所がシングルセレクトの場合
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_EigyoshoSearch<% = xSecond %>_Shiiresaki(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_EigyoshoSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 営業所がマルチセレクトの場合
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_EigyoshoSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_EigyoshoSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 営業所がマルチセレクトの場合
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_EigyoshoSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
