<!-- GyotaiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : GyotaiSearch_js.asp
'*  機能概要        : 業態検索レイヤー共通Javascript処理
'*  備考            : common_t\selectbox_param\gyotai配下から利用
'*  更新履歴        : Rev 15.1.6 新規作成 by 藤本
'************************************************************************

Sub asIncludeGyotaiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeGyotaiSearchHeader_Param()
'*  機能概要    : 業態検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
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
var agGyotaiSearch<% = xSecond %>_Id_SelectBox    = "idGyotaiSelector";
var agGyotaiSearch<% = xSecond %>_Id_KigyoSelect  = "";
var agGyotaiSearch<% = xSecond %>_Id_GyotaiSelect = "";
var agGyotaiSearch<% = xSecond %>_ValueType		 = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";

<%'検索用パラメータ'%>
var agGyotaiSearch<% = xSecond %>_DispMaxCnt;
var agGyotaiSearch<% = xSecond %>_CodeFrom;
var agGyotaiSearch<% = xSecond %>_CodeTo;
var agGyotaiSearch<% = xSecond %>_Name;
var agGyotaiSearch<% = xSecond %>_SelKigyoCd    = "0";
var agGyotaiSearch<% = xSecond %>_SelSelGyotai  = "0";


$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agGyotaiSearch<% = xSecond %>_Id_SelectBox    = "idGyotaiSelector";
		agGyotaiSearch<% = xSecond %>_Id_KigyoSelect  = "";
		agGyotaiSearch<% = xSecond %>_Id_GyotaiSelect  = "";
		agGyotaiSearch<% = xSecond %>_ValueType		 = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agGyotaiSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agGyotaiSearch<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agGyotaiSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").size() != 0) {
			agGyotaiSearch<% = xSecond %>_Id_GyotaiSelect = $("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").val();
		}
		if ($("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agGyotaiSearch<% = xSecond %>_ValueType = $("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agGyotaiSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeGyotaiSearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idGyotaiSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateGyotaiSearch<% = xSecond %>()) {
			cfExecuteGyotaiSearch<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmGyotaiSearch<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".GyotaiSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idGyotaiSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idGyotaiSearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".GyotaiSearchAreaOpener<% = xSecond %>").live) {
			$(document).on("click" , ".GyotaiSearchAreaOpener<% = xSecond %>" , xFuncShowLayer);
		}
		if ($("#idGyotaiSearchArea<% = xSecond %>_btnSearch").live) {
			$(document).on("click" , "#idGyotaiSearchArea<% = xSecond %>_btnSearch" , xFuncSearch);
		}
		if ($("#idGyotaiSearchArea<% = xSecond %>_btnClear").live) {
			$(document).on("click" , "#idGyotaiSearchArea<% = xSecond %>_btnClear" , xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeGyotaiSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfInitializeGyotaiSearchArea<% = xSecond %>() {
	$("#frmGyotaiSearch<% = xSecond %>").get()[0].reset();
	$("#idGyotaiSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateGyotaiSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfValidateGyotaiSearch<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idGyotaiSearch<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idGyotaiSearch<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idGyotaiSearch<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idGyotaiSearch<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idGyotaiSearch<% = xSecond %>_txtCodeFrom", "idGyotaiSearch<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idGyotaiSearch<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idGyotaiSearch<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteGyotaiSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfExecuteGyotaiSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idGyotaiSearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agGyotaiSearch<% = xSecond %>_DispMaxCnt = $("#idGyotaiSearch<% = xSecond %>_selDispMaxCnt").val();
		agGyotaiSearch<% = xSecond %>_CodeFrom   = $("#idGyotaiSearch<% = xSecond %>_txtCodeFrom").val();
		agGyotaiSearch<% = xSecond %>_CodeTo     = $("#idGyotaiSearch<% = xSecond %>_txtCodeTo").val();
		agGyotaiSearch<% = xSecond %>_Name       = $("#idGyotaiSearch<% = xSecond %>_txtName").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agGyotaiSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agGyotaiSearch<% = xSecond %>_Id_KigyoSelect)) {
			agGyotaiSearch<% = xSecond %>_SelKigyoCd = $("#" + agGyotaiSearch<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
		if (agGyotaiSearch<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agGyotaiSearch<% = xSecond %>_Id_GyotaiSelect)) {
			agGyotaiSearch<% = xSecond %>_SelSelGyotai = $("#" + agGyotaiSearch<% = xSecond %>_Id_GyotaiSelect).val();
		}
	}
	<%' 選択設定単位取得 %>
	var agGyotaiSelect_CopyMotoSettingMode = $("input[name=rdoSetteiTanni_FukushaMoto]:checked").val();
	
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	var xTenpoKubun = $("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
	if (xTenpoKubun == undefined || xTenpoKubun == "") {
		xTenpoKubun = agSelect_Common_TenpoKubun;
	}
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idGyotaiSearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "gyotai/GyotaiSearch_ajax.asp"
		  , { strSelectId				: agGyotaiSearch<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: xTenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agGyotaiSearch<% = xSecond %>_SelKigyoCd
			, lngSelGyotaiCd			: agGyotaiSearch<% = xSecond %>_SelSelGyotai
			, intDispMaxCnt				: agGyotaiSearch<% = xSecond %>_DispMaxCnt
			, intValueType				: agGyotaiSearch<% = xSecond %>_ValueType			
			, strCodeFrom				: agGyotaiSearch<% = xSecond %>_CodeFrom
			, strCodeTo					: agGyotaiSearch<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agGyotaiSearch<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agGyotaiSearch<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, hidCopyMotoSettingMode	: agGyotaiSelect_CopyMotoSettingMode
			}
		  , function(text, status) {cfExecuteGyotaiSearch<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteGyotaiSearch<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idGyotaiSearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idGyotaiSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_GyotaiSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfOnClickLink_GyotaiSearch<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_GyotaiSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 業態がマルチセレクトの場合
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfOnChangeCheckBox_GyotaiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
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
'*  JS関数名    : cfChangeAllCheckbox_GyotaiSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfChangeAllCheckbox_GyotaiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
	if (vFlg) {
		$("#idGyotaiSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", true);
		$("#" + vIdSelect).find("option").prop("selected", true);
		$("#idOption0_" + vIdSelect).prop("selected", false);
	} else {
		$("#idGyotaiSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", false);
		$("#" + vIdSelect).find("option").prop("selected", false);
		$("#idOption0_" + vIdSelect).prop("selected", true);
	}
}

//-->
</script>
<%
End Sub
%>
