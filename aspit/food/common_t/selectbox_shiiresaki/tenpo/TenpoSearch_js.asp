<!-- TenpoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoSearch_js.asp
'*  機能概要        : 店舗検索レイヤー(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 14.9.24  jQueryのattrを廃止 by 鈴木
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 17.9.25  No.17_040 タイムアウトを無効化 by 鈴木
'*                  : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
'*                  : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）「(ID名)_IsChoai」「(ID名)_ExcludeUnavailable」を追加 by 廣瀬
'************************************************************************

Sub csIncludeTenpoSearchHeader_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpoSearchHeader_Shiiresaki()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 17.9.25  No.17_040 タイムアウトを無効化 by 鈴木
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
'*              : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）「(ID名)_IsChoai」「(ID名)_ExcludeUnavailable」を追加 by 廣瀬
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 0

'■変数（HTMLのID）
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox    = "idTenpoSelector";
var agTenpoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect = "idEigyoshoSelector";
var agTenpoSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = "idKigyoSelector";
var agTenpoSearch<% = xSecond %>_Shiiresaki_Id_BunsekiGroup = "selBunsekiGroup";<%'現在、"Id_BunsekiGroup"は指定されていない模様。"selBunsekiGroup"が定義されているのは売上比較分析(tar810)のみ'%>
var agTenpoSearch<% = xSecond %>_Shiiresaki_ValueType       = "<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>";
var agTenpoSearch<% = xSecond %>_Shiiresaki_FlagNoSelect = "1";
var agTenpoSearch<% = xSecond %>_Shiiresaki_BunsekiGroup  = "0";
var agTenpoSearch<% = xSecond %>_Shiiresaki_FlgTenpoTanka = "9";
var agTenpoSearch<% = xSecond %>_Shiiresaki_FlgHacchuBunrui = "0";
var agTenpoSearch<% = xSecond %>_Shiiresaki_IsChoai = "0";
var agTenpoSearch<% = xSecond %>_Shiiresaki_ExcludeUnavailable = "0";
<%'検索用パラメータ'%>
var agTenpoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt;
var agTenpoSearch<% = xSecond %>_Shiiresaki_CodeFrom;
var agTenpoSearch<% = xSecond %>_Shiiresaki_CodeTo;
var agTenpoSearch<% = xSecond %>_Shiiresaki_Name;
var agTenpoSearch<% = xSecond %>_Shiiresaki_SelKigyoCd    = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'店舗検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
        var _IdEigyoshoSelect = agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdEigyoshoSelect";
        if ($("#" + _IdEigyoshoSelect).size() != 0) {
            agTenpoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect = $("#" + _IdEigyoshoSelect).val();
        }
		var _IsChoai = agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IsChoai";
        if ($("#" + _IsChoai).size() != 0) {
            agTenpoSearch<% = xSecond %>_Shiiresaki_IsChoai = $("#" + _IsChoai).val();
        }
		var _ExcludeUnavailable = agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ExcludeUnavailable";
        if ($("#" + _ExcludeUnavailable).size() != 0) {
            agTenpoSearch<% = xSecond %>_Shiiresaki_ExcludeUnavailable = $("#" + _ExcludeUnavailable).val();
        }
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agTenpoSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".Id_BunsekiGroup").size() != 0) {agTenpoSearch<% = xSecond %>_Shiiresaki_Id_BunsekiGroup = $(this).children(".Id_BunsekiGroup").val();}
		if ($(this).children(".FlgTenpoTanka").size()   != 0) {agTenpoSearch<% = xSecond %>_Shiiresaki_FlgTenpoTanka   = $(this).children(".FlgTenpoTanka").val();}
		if ($(this).children(".FlgHacchuBunrui").size() != 0) {agTenpoSearch<% = xSecond %>_Shiiresaki_FlgHacchuBunrui = $(this).children(".FlgHacchuBunrui").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").size() != 0) {
			agTenpoSearch<% = xSecond %>_Shiiresaki_ValueType = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ValueType").val();
		}
		if ($("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").size() != 0) {
			agTenpoSearch<% = xSecond %>_Shiiresaki_FlagNoSelect = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagNoSelect").val();
		}
		if ($("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagTenpoTanka").size() != 0) {
			agTenpoSearch<% = xSecond %>_Shiiresaki_FlgTenpoTanka = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagTenpoTanka").val();
		}
		if ($("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagHacchuBunrui").size() != 0) {
			agTenpoSearch<% = xSecond %>_Shiiresaki_FlgHacchuBunrui = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_FlagHacchuBunrui").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeTenpoSearchArea<% = xSecond %>_Shiiresaki();
		cfOpenPopup<% = xSecond %>("idTenpoSearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateTenpoSearch<% = xSecond %>_Shiiresaki()) {
			cfExecuteTenpoSearch<% = xSecond %>_Shiiresaki(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmTenpoSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".TenpoSearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
		$(document).on("click", "#idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
		$(document).on("click", "#idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
	} else {
		if ($(".TenpoSearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
			$(".TenpoSearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
		}
		if ($("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
			$("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
			$("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpoSearchArea_Shiiresaki
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeTenpoSearchArea<% = xSecond %>_Shiiresaki() {
	$("#frmTenpoSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	$("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpoSearch_Shiiresaki
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfValidateTenpoSearch<% = xSecond %>_Shiiresaki() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", "idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idTenpoSearch<% = xSecond %>_Shiiresaki_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idTenpoSearch<% = xSecond %>_Shiiresaki_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpoSearch_Shiiresaki
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteTenpoSearch<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idTenpoSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agTenpoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt = $("#idTenpoSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt").val();
		agTenpoSearch<% = xSecond %>_Shiiresaki_CodeFrom   = $("#idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom").val();
		agTenpoSearch<% = xSecond %>_Shiiresaki_CodeTo     = $("#idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeTo").val();
		agTenpoSearch<% = xSecond %>_Shiiresaki_Name       = $("#idTenpoSearch<% = xSecond %>_Shiiresaki_txtName").val();
		<%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agTenpoSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect != "" && cfIsSingleFormItem(agTenpoSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect)) {
			agTenpoSearch<% = xSecond %>_Shiiresaki_SelKigyoCd = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_KigyoSelect).val();
		}
		<%' 選択分析グループ取得（分析グループ選択(単一選択フォームアイテム)が存在する場合） '%>
		if (agTenpoSearch<% = xSecond %>_Shiiresaki_Id_BunsekiGroup != "" && cfIsSingleFormItem(agTenpoSearch<% = xSecond %>_Shiiresaki_Id_BunsekiGroup)) {
			agTenpoSearch<% = xSecond %>_Shiiresaki_BunsekiGroup = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_BunsekiGroup).val();
		}
	}
    <%' 選択営業所CD取得 '%>
    var xEigyoshoCode = agSelect_Common_LogonEigyoshoCd;
    if (cfIsSingleSelectBox(agTenpoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect)) {
        xEigyoshoCode = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect).val();
    }
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	var xTenpoKubun = $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ThisTenpoKubun").val();
	if (xTenpoKubun == undefined || xTenpoKubun == "") {
		xTenpoKubun = agSelect_Common_TenpoKubun;
	}
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
		(  "../../common_t/selectbox_shiiresaki/tenpo/TenpoSearch_ajax.asp"
		  , { strSelectId				: agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: xEigyoshoCode
			, intTenpoKubun				: xTenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agTenpoSearch<% = xSecond %>_Shiiresaki_SelKigyoCd
			, intDispMaxCnt				: agTenpoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt
			, strCodeFrom				: agTenpoSearch<% = xSecond %>_Shiiresaki_CodeFrom
			, strCodeTo					: agTenpoSearch<% = xSecond %>_Shiiresaki_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agTenpoSearch<% = xSecond %>_Shiiresaki_Name)
			, intFlgNoSelect			: agTenpoSearch<% = xSecond %>_Shiiresaki_FlagNoSelect
			, strBunsekiGroup			: agTenpoSearch<% = xSecond %>_Shiiresaki_BunsekiGroup
			, intFlgTenpoTanka			: agTenpoSearch<% = xSecond %>_Shiiresaki_FlgTenpoTanka
			, intFlgHacchuBunrui		: agTenpoSearch<% = xSecond %>_Shiiresaki_FlgHacchuBunrui
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agTenpoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, intValueType				: agTenpoSearch<% = xSecond %>_Shiiresaki_ValueType
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, intIsChoai				: agTenpoSearch<% = xSecond %>_Shiiresaki_IsChoai
			, intExcludeUnavailable		: agTenpoSearch<% = xSecond %>_Shiiresaki_ExcludeUnavailable
			}
		  , function(text, status) {cfExecuteTenpoSearch<% = xSecond %>_Shiiresaki_CallBack(text, status);}
		);
}
function cfExecuteTenpoSearch<% = xSecond %>_Shiiresaki_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idTenpoSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_TenpoSearch_Shiiresaki
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_TenpoSearch<% = xSecond %>_Shiiresaki(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_TenpoSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_TenpoSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_TenpoSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_TenpoSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idTenpoSearchArea<% = xSecond %>_Shiiresaki_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
