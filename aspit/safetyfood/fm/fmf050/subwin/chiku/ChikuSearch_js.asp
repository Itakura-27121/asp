<!-- ChikuSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : ChikuSearch_js.asp
'*  機能概要        : 地区検索レイヤー共通Javascript処理
'*  備考            : food\common_t\selectbox_param\chiku を食の安心での利用のため移植
'*  更新履歴        : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************

Sub csIncludeChikuSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeChikuSearchHeader_Param()
'*  機能概要    : 地区検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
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
var agChikuSearch<% = xSecond %>_Id_SelectBox    = "idChikuSelector";
var agChikuSearch<% = xSecond %>_Id_KigyoSelect  = "";
var agChikuSearch<% = xSecond %>_ValueType		 = "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>";
<%'検索用パラメータ'%>
var agChikuSearch<% = xSecond %>_DispMaxCnt;
var agChikuSearch<% = xSecond %>_CodeFrom;
var agChikuSearch<% = xSecond %>_CodeTo;
var agChikuSearch<% = xSecond %>_Name;
var agChikuSearch<% = xSecond %>_SelKigyoCd    = "0";


$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agChikuSearch<% = xSecond %>_Id_SelectBox    = "idChikuSelector";
		agChikuSearch<% = xSecond %>_Id_KigyoSelect  = "";
		agChikuSearch<% = xSecond %>_ValueType		 = "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agChikuSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agChikuSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agChikuSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agChikuSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agChikuSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agChikuSearch<% = xSecond %>_ValueType = $("#" + agChikuSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agChikuSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agChikuSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeChikuSearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idChikuSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateChikuSearch<% = xSecond %>()) {
			cfExecuteChikuSearch<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmChikuSearch<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".ChikuSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idChikuSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idChikuSearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".ChikuSearchAreaOpener<% = xSecond %>").live) {
			$(".ChikuSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idChikuSearchArea<% = xSecond %>_btnSearch").live) {
			$("#idChikuSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idChikuSearchArea<% = xSecond %>_btnClear").live) {
			$("#idChikuSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeChikuSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
function cfInitializeChikuSearchArea<% = xSecond %>() {
	$("#frmChikuSearch<% = xSecond %>").get()[0].reset();
	$("#idChikuSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateChikuSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
function cfValidateChikuSearch<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idChikuSearch<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idChikuSearch<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idChikuSearch<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idChikuSearch<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idChikuSearch<% = xSecond %>_txtCodeFrom", "idChikuSearch<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idChikuSearch<% = xSecond %>_txtName");
	<%'文字数チェック(20byte) '%>
	if (!cfValidateZenkakuLength_ById("idChikuSearch<% = xSecond %>_txtName", 20)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteChikuSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
function cfExecuteChikuSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idChikuSearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agChikuSearch<% = xSecond %>_DispMaxCnt = $("#idChikuSearch<% = xSecond %>_selDispMaxCnt").val();
		agChikuSearch<% = xSecond %>_CodeFrom   = $("#idChikuSearch<% = xSecond %>_txtCodeFrom").val();
		agChikuSearch<% = xSecond %>_CodeTo     = $("#idChikuSearch<% = xSecond %>_txtCodeTo").val();
		agChikuSearch<% = xSecond %>_Name       = $("#idChikuSearch<% = xSecond %>_txtName").val();
		agChikuSearch<% = xSecond %>_SelKigyoCd    = "0";
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agChikuSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agChikuSearch<% = xSecond %>_Id_KigyoSelect)) {
			agChikuSearch<% = xSecond %>_SelKigyoCd = $("#" + agChikuSearch<% = xSecond %>_Id_KigyoSelect).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idChikuSearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_param/chiku/ChikuSearch_ajax.asp"
		  , { strSelectId				: agChikuSearch<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agChikuSearch<% = xSecond %>_SelKigyoCd
			, intDispMaxCnt				: agChikuSearch<% = xSecond %>_DispMaxCnt
			, intValueType				: agChikuSearch<% = xSecond %>_ValueType
			, strCodeFrom				: agChikuSearch<% = xSecond %>_CodeFrom
			, strCodeTo					: agChikuSearch<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agChikuSearch<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agChikuSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agChikuSearch<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteChikuSearch<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteChikuSearch<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idChikuSearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idChikuSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_ChikuSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
function cfOnClickLink_ChikuSearch<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_ChikuSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
function cfOnChangeCheckBox_ChikuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_ChikuSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
function cfChangeAllCheckbox_ChikuSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idChikuSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
