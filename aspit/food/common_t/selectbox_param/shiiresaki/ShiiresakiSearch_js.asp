<!-- ShiiresakiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiSearch_js.asp
'*  機能概要        : 仕入先検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.10 「(ID名)_FlagRefineOnlyKigyo」の追加 by 吉村
'*                  : Rev 13.12.17 「(ID名)_ExcludeAutoKenpinKubun」の追加 by 吉村
'*                  : Rev 13.12.20 「FlgNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 14.3.20  「(ID名)_ReferTorihikiSetting」の追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************

Sub csIncludeShiiresakiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresakiSearchHeader_Param()
'*  機能概要    : 仕入先検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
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
var agShiiresakiSearch<% = xSecond %>_Id_SelectBox;
var agShiiresakiSearch<% = xSecond %>_Id_KigyoSelect;
var agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect;
var agShiiresakiSearch<% = xSecond %>_FlagNoSelect;
var agShiiresakiSearch<% = xSecond %>_FlagRefineOnlyKigyo;
var agShiiresakiSearch<% = xSecond %>_ExcludeAutoKenpinKubun;
var agShiiresakiSearch<% = xSecond %>_ReferTorihikiSetting;
var agShiiresakiSearch<% = xSecond %>_ShowNotTraded ;
<%'検索用パラメータ'%>
var agShiiresakiSearch<% = xSecond %>_DispMaxCnt;
var agShiiresakiSearch<% = xSecond %>_ValueType;
var agShiiresakiSearch<% = xSecond %>_DataType;
var agShiiresakiSearch<% = xSecond %>_CodeFrom;
var agShiiresakiSearch<% = xSecond %>_CodeTo;
var agShiiresakiSearch<% = xSecond %>_Name;
var agShiiresakiSearch<% = xSecond %>_SelKigyoCd = "0";
var agShiiresakiSearch<% = xSecond %>_SelTenpo = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agShiiresakiSearch<% = xSecond %>_Id_SelectBox   = "idShiiresakiSelector";
		agShiiresakiSearch<% = xSecond %>_Id_KigyoSelect = "";
		agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect = "";
		agShiiresakiSearch<% = xSecond %>_FlagNoSelect = "1";
		agShiiresakiSearch<% = xSecond %>_ValueType = "<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>";
		agShiiresakiSearch<% = xSecond %>_FlagRefineOnlyKigyo = "0";
		agShiiresakiSearch<% = xSecond %>_ExcludeAutoKenpinKubun = "";
		agShiiresakiSearch<% = xSecond %>_ReferTorihikiSetting = "0";
		agShiiresakiSearch<% = xSecond %>_ShowNotTraded = "0";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()   != 0) {agShiiresakiSearch<% = xSecond %>_Id_SelectBox   = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size() != 0) {agShiiresakiSearch<% = xSecond %>_Id_KigyoSelect = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()       != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()      != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agShiiresakiSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
			agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
		}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
			agShiiresakiSearch<% = xSecond %>_FlagNoSelect = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
		}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agShiiresakiSearch<% = xSecond %>_ValueType = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_FlagRefineOnlyKigyo").size() != 0) {
			agShiiresakiSearch<% = xSecond %>_FlagRefineOnlyKigyo = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_FlagRefineOnlyKigyo").val();
		}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ExcludeAutoKenpinKubun").size() != 0) {
			agShiiresakiSearch<% = xSecond %>_ExcludeAutoKenpinKubun = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ExcludeAutoKenpinKubun").val();
		}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ReferTorihikiSetting").size() != 0) {
			agShiiresakiSearch<% = xSecond %>_ReferTorihikiSetting = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ReferTorihikiSetting").val();
		}
		if ($("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ShowNotTraded").size() != 0) {
		    agShiiresakiSearch<% = xSecond %>_ShowNotTraded = $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "_ShowNotTraded").val();
		}
        if (agShiiresakiSearch<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect))) {
                agShiiresakiSearch<% = xSecond %>_FlagNoSelect = "1";
            }
        }
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agShiiresakiSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeShiiresakiSearchArea<% = xSecond %>();
		if (agShiiresakiSearch<% = xSecond %>_ValueType == "<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU %>") {
			$("#rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>").prop("checked", true);
			$("#idShiiresakiSearchArea<% = xSecond %>_trDataType").show();
		}
		cfOpenPopup<% = xSecond %>("idShiiresakiSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateShiiresakiSearch<% = xSecond %>()) {
			cfExecuteShiiresakiSearch<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmShiiresakiSearch<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".ShiiresakiSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idShiiresakiSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idShiiresakiSearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".ShiiresakiSearchAreaOpener<% = xSecond %>").live) {
			$(".ShiiresakiSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idShiiresakiSearchArea<% = xSecond %>_btnSearch").live) {
			$("#idShiiresakiSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idShiiresakiSearchArea<% = xSecond %>_btnClear").live) {
			$("#idShiiresakiSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeShiiresakiSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeShiiresakiSearchArea<% = xSecond %>() {
	$("#frmShiiresakiSearch<% = xSecond %>").get()[0].reset();
	$("#idShiiresakiSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateShiiresakiSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfValidateShiiresakiSearch<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idShiiresakiSearch<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idShiiresakiSearch<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idShiiresakiSearch<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idShiiresakiSearch<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idShiiresakiSearch<% = xSecond %>_txtCodeFrom", "idShiiresakiSearch<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idShiiresakiSearch<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idShiiresakiSearch<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteShiiresakiSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteShiiresakiSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idShiiresakiSearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agShiiresakiSearch<% = xSecond %>_DispMaxCnt = $("#idShiiresakiSearch<% = xSecond %>_selDispMaxCnt").val();
		agShiiresakiSearch<% = xSecond %>_DataType   = $("input[name='rdoShiiresakiSearch<% = xSecond %>_DataType']:checked").val();
		agShiiresakiSearch<% = xSecond %>_CodeFrom   = $("#idShiiresakiSearch<% = xSecond %>_txtCodeFrom").val();
		agShiiresakiSearch<% = xSecond %>_CodeTo     = $("#idShiiresakiSearch<% = xSecond %>_txtCodeTo").val();
		agShiiresakiSearch<% = xSecond %>_Name       = $("#idShiiresakiSearch<% = xSecond %>_txtName").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agShiiresakiSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agShiiresakiSearch<% = xSecond %>_Id_KigyoSelect)) {
			agShiiresakiSearch<% = xSecond %>_SelKigyoCd = $("#" + agShiiresakiSearch<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択店舗Index取得（店舗選択(シングルセレクト)が存在する場合） '%>
		if (agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect)) {
			agShiiresakiSearch<% = xSecond %>_SelTenpo = $("#" + agShiiresakiSearch<% = xSecond %>_Id_TenpoSelect).val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idShiiresakiSearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_param/shiiresaki/ShiiresakiSearch_ajax.asp"
		  , { strSelectId				: agShiiresakiSearch<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agShiiresakiSearch<% = xSecond %>_SelKigyoCd
			, strSelTenpoIndex			: agShiiresakiSearch<% = xSecond %>_SelTenpo
			, intFlgNoSelect			: agShiiresakiSearch<% = xSecond %>_FlagNoSelect
			, intDispMaxCnt				: agShiiresakiSearch<% = xSecond %>_DispMaxCnt
			, intValueType				: agShiiresakiSearch<% = xSecond %>_ValueType
			, intDataType				: agShiiresakiSearch<% = xSecond %>_DataType
			, strCodeFrom				: agShiiresakiSearch<% = xSecond %>_CodeFrom
			, strCodeTo					: agShiiresakiSearch<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agShiiresakiSearch<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agShiiresakiSearch<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, intFlagRefineOnlyKigyo	: agShiiresakiSearch<% = xSecond %>_FlagRefineOnlyKigyo
			, strExcludeAutoKenpinKubun	: agShiiresakiSearch<% = xSecond %>_ExcludeAutoKenpinKubun
			, intReferTorihikiSetting	: agShiiresakiSearch<% = xSecond %>_ReferTorihikiSetting
			, intShowNotTraded	: agShiiresakiSearch<% = xSecond %>_ShowNotTraded
			}
		  , function(text, status) {cfExecuteShiiresakiSearch<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteShiiresakiSearch<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idShiiresakiSearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idShiiresakiSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_ShiiresakiSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue    : セレクト用の値
'*  備考        : 仕入先がシングルセレクトの場合
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_ShiiresakiSearch<% = xSecond %>(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_ShiiresakiSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_ShiiresakiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_ShiiresakiSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_ShiiresakiSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idShiiresakiSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
