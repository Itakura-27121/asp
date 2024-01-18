<!-- KigyoSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoSearch_js.asp
'*  機能概要        : 企業検索レイヤー(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 14.9.24  jQueryのattrを廃止 by 鈴木
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 17.9.25  No.17_040 タイムアウトを無効化 by 鈴木
'*                  : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
'*                  : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）「(ID名)_IsChoai」「(ID名)_ExcludeUnavailable」を追加 by 廣瀬
'************************************************************************

Sub csIncludeKigyoSearchHeader_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKigyoSearchHeader_Shiiresaki()
'*  機能概要    : 企業検索レイヤー用のJavascript定義文を作成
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
var agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox    = "idKigyoSelector";
var agKigyoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect = "idEigyoshoSelector";
var agKigyoSearch<% = xSecond %>_Shiiresaki_IsChoai = "0";
var agKigyoSearch<% = xSecond %>_Shiiresaki_ExcludeUnavailable = "0";
<%'検索用パラメータ'%>
var agKigyoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt;
var agKigyoSearch<% = xSecond %>_Shiiresaki_CodeFrom;
var agKigyoSearch<% = xSecond %>_Shiiresaki_CodeTo;
var agKigyoSearch<% = xSecond %>_Shiiresaki_Name;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'企業検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()      != 0) {agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox       = $(this).children(".Id_SelectBox").val();}
        var _IdEigyoshoSelect = agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IdEigyoshoSelect";
        if ($("#" + _IdEigyoshoSelect).size() != 0) {
            agKigyoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect = $("#" + _IdEigyoshoSelect).val();
        }
		var _IsChoai = agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_IsChoai";
        if ($("#" + _IsChoai).size() != 0) {
            agKigyoSearch<% = xSecond %>_Shiiresaki_IsChoai = $("#" + _IsChoai).val();
        }
		var _ExcludeUnavailable = agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "_ExcludeUnavailable";
        if ($("#" + _ExcludeUnavailable).size() != 0) {
            agKigyoSearch<% = xSecond %>_Shiiresaki_ExcludeUnavailable = $("#" + _ExcludeUnavailable).val();
        }
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeKigyoSearchArea<% = xSecond %>_Shiiresaki();
		cfOpenPopup<% = xSecond %>("idKigyoSearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateKigyoSearch<% = xSecond %>_Shiiresaki()) {
			cfExecuteKigyoSearch<% = xSecond %>_Shiiresaki(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmKigyoSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".KigyoSearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
		$(document).on("click", "#idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
		$(document).on("click", "#idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
	} else {
		if ($(".KigyoSearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
			$(".KigyoSearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
		}
		if ($("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
			$("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
			$("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeKigyoSearchArea_Shiiresaki
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeKigyoSearchArea<% = xSecond %>_Shiiresaki() {
	$("#frmKigyoSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	$("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateKigyoSearch_Shiiresaki
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfValidateKigyoSearch<% = xSecond %>_Shiiresaki() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom", "idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idKigyoSearch<% = xSecond %>_Shiiresaki_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idKigyoSearch<% = xSecond %>_Shiiresaki_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteKigyoSearch_Shiiresaki
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteKigyoSearch<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idKigyoSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agKigyoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt = $("#idKigyoSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt").val();
		agKigyoSearch<% = xSecond %>_Shiiresaki_CodeFrom   = $("#idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom").val();
		agKigyoSearch<% = xSecond %>_Shiiresaki_CodeTo     = $("#idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeTo").val();
		agKigyoSearch<% = xSecond %>_Shiiresaki_Name       = $("#idKigyoSearch<% = xSecond %>_Shiiresaki_txtName").val();
	}
    <%' 選択営業所CD取得 '%>
    var xEigyoshoCode = agSelect_Common_LogonEigyoshoCd;
    if (cfIsSingleSelectBox(agKigyoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect)) {
        xEigyoshoCode = $("#" + agKigyoSearch<% = xSecond %>_Shiiresaki_Id_EigyoshoSelect).val();
    }
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
		(  "../../common_t/selectbox_shiiresaki/kigyo/KigyoSearch_ajax.asp"
		  , { strSelectId				: agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: xEigyoshoCode
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, intDispMaxCnt				: agKigyoSearch<% = xSecond %>_Shiiresaki_DispMaxCnt
			, strCodeFrom				: agKigyoSearch<% = xSecond %>_Shiiresaki_CodeFrom
			, strCodeTo					: agKigyoSearch<% = xSecond %>_Shiiresaki_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agKigyoSearch<% = xSecond %>_Shiiresaki_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agKigyoSearch<% = xSecond %>_Shiiresaki_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, intIsChoai				: agKigyoSearch<% = xSecond %>_Shiiresaki_IsChoai
			, intExcludeUnavailable		: agKigyoSearch<% = xSecond %>_Shiiresaki_ExcludeUnavailable
			}
		  , function(text, status) {cfExecuteKigyoSearch<% = xSecond %>_Shiiresaki_CallBack(text, status);}
		);
}
function cfExecuteKigyoSearch<% = xSecond %>_Shiiresaki_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idKigyoSearchArea<% = xSecond %>_Shiiresaki image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_KigyoSearch_Shiiresaki
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue  : value値
'*  備考        : 企業がシングルセレクトの場合
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_KigyoSearch<% = xSecond %>_Shiiresaki(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_KigyoSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 企業がマルチセレクトの場合
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_KigyoSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_KigyoSearchMultiSelect_Shiiresaki
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 企業がマルチセレクトの場合
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_KigyoSearchMultiSelect<% = xSecond %>_Shiiresaki(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idKigyoSearchArea<% = xSecond %>_Shiiresaki_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
