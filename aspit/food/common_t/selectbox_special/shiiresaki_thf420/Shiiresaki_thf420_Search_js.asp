<!-- Shiiresaki_thf420_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf420_Search_js.asp
'*  機能概要        : 仕入先検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.12.24 新規作成 by 田坂
'************************************************************************

Sub csIncludeShiiresaki_thf420_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresaki_thf420_SearchHeader_Param()
'*  機能概要    : 仕入先検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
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
var agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox   = "idShiiresaki_thf420_Selector";
var agShiiresaki_thf420_Search<% = xSecond %>_FlagNoSelect = "1";
<%'検索用パラメータ'%>
var agShiiresaki_thf420_Search<% = xSecond %>_DispMaxCnt;
var agShiiresaki_thf420_Search<% = xSecond %>_ValueType = "<% = G_CON_SHIIRESAKI_thf420_SELECT_VALUE_TYPE_CODE %>";	<%' セレクトボックスの値の持ち方 '%>
var agShiiresaki_thf420_Search<% = xSecond %>_CodeFrom;
var agShiiresaki_thf420_Search<% = xSecond %>_CodeTo;
var agShiiresaki_thf420_Search<% = xSecond %>_Name;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox   = "idShiiresaki_thf420_Selector";
		agShiiresaki_thf420_Search<% = xSecond %>_ValueType = "<% = G_CON_SHIIRESAKI_thf420_SELECT_VALUE_TYPE_CODE %>";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()   != 0) {agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox   = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".LayerTop").size()       != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()      != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
			agShiiresaki_thf420_Search<% = xSecond %>_FlagNoSelect = $("#" + agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
		}
		if ($("#" + agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agShiiresaki_thf420_Search<% = xSecond %>_ValueType = $("#" + agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeShiiresaki_thf420_SearchArea<% = xSecond %>();

		cfOpenPopup<% = xSecond %>("idShiiresaki_thf420_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateShiiresaki_thf420_Search<% = xSecond %>()) {
			cfExecuteShiiresaki_thf420_Search<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmShiiresaki_thf420_Search<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".Shiiresaki_thf420_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idShiiresaki_thf420_SearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idShiiresaki_thf420_SearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".Shiiresaki_thf420_SearchAreaOpener<% = xSecond %>").live) {
			$(".Shiiresaki_thf420_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idShiiresaki_thf420_SearchArea<% = xSecond %>_btnSearch").live) {
			$("#idShiiresaki_thf420_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idShiiresaki_thf420_SearchArea<% = xSecond %>_btnClear").live) {
			$("#idShiiresaki_thf420_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeShiiresaki_thf420_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'************************************************************************
%>
function cfInitializeShiiresaki_thf420_SearchArea<% = xSecond %>() {
	$("#frmShiiresaki_thf420_Search<% = xSecond %>").get()[0].reset();
	$("#idShiiresaki_thf420_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateShiiresaki_thf420_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'************************************************************************
%>
function cfValidateShiiresaki_thf420_Search<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idShiiresaki_thf420_Search<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idShiiresaki_thf420_Search<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idShiiresaki_thf420_Search<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idShiiresaki_thf420_Search<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idShiiresaki_thf420_Search<% = xSecond %>_txtCodeFrom", "idShiiresaki_thf420_Search<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idShiiresaki_thf420_Search<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idShiiresaki_thf420_Search<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteShiiresaki_thf420_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'************************************************************************
%>
function cfExecuteShiiresaki_thf420_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idShiiresaki_thf420_SearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agShiiresaki_thf420_Search<% = xSecond %>_DispMaxCnt = $("#idShiiresaki_thf420_Search<% = xSecond %>_selDispMaxCnt").val();
		agShiiresaki_thf420_Search<% = xSecond %>_CodeFrom   = $("#idShiiresaki_thf420_Search<% = xSecond %>_txtCodeFrom").val();
		agShiiresaki_thf420_Search<% = xSecond %>_CodeTo     = $("#idShiiresaki_thf420_Search<% = xSecond %>_txtCodeTo").val();
		agShiiresaki_thf420_Search<% = xSecond %>_Name       = $("#idShiiresaki_thf420_Search<% = xSecond %>_txtName").val();
	}
	
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();

	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idShiiresaki_thf420_SearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/shiiresaki_thf420/Shiiresaki_thf420_Search_ajax.asp"
		  , { strSelectId				: agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, intFlgNoSelect			: agShiiresaki_thf420_Search<% = xSecond %>_FlagNoSelect
			, intDispMaxCnt				: agShiiresaki_thf420_Search<% = xSecond %>_DispMaxCnt
			, intValueType				: agShiiresaki_thf420_Search<% = xSecond %>_ValueType
			, strCodeFrom				: agShiiresaki_thf420_Search<% = xSecond %>_CodeFrom
			, strCodeTo					: agShiiresaki_thf420_Search<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agShiiresaki_thf420_Search<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agShiiresaki_thf420_Search<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteShiiresaki_thf420_Search<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteShiiresaki_thf420_Search<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idShiiresaki_thf420_SearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idShiiresaki_thf420_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Shiiresaki_thf420_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue    : セレクト用の値
'*  備考        : 仕入先がシングルセレクトの場合
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'************************************************************************
%>
function cfOnClickLink_Shiiresaki_thf420_Search<% = xSecond %>(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Shiiresaki_thf420_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'************************************************************************
%>
function cfOnChangeCheckBox_Shiiresaki_thf420_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_Shiiresaki_thf420_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'************************************************************************
%>
function cfChangeAllCheckbox_Shiiresaki_thf420_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idShiiresaki_thf420_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
