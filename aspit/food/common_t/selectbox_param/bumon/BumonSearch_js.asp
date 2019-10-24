<!-- BumonSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : BumonSearch_js.asp
'*  機能概要        : 部門検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.12.8  新規作成 by 末永
'*                  : Rev 15.1.29  バグ修正・「OneDataAutoSelected」オプションを追加 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.2.19  店舗セレクト連動時のみ選択店舗を表示 by 末永
'*                  : Rev 15.3.16  iPhone対応 by 吉村
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 15.4.14  「BumonKitenDate」オプションを追加 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「(ID名)_ValueKigyoCd」「(ID名)_ValueTenpoCd」オプションを追加 by 吉村
'************************************************************************

Sub csIncludeBumonSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeBumonSearchHeader_Param()
'*  機能概要    : 部門検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*              : Rev 15.1.29  関数定義バグ修正・「OneDataAutoSelected」オプションを追加 by 吉村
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
var agBumonSearch<% = xSecond %>_Id_SelectBox;
var agBumonSearch<% = xSecond %>_Id_KigyoSelect;
var agBumonSearch<% = xSecond %>_Id_TenpoSelect;
var agBumonSearch<% = xSecond %>_FlagNoSelect;
var agBumonSearch<% = xSecond %>_EnableNoConfig;
var agBumonSearch<% = xSecond %>_NoDataToNoConfig;
var agBumonSearch<% = xSecond %>_OneDataAutoSelected;
var agBumonSearch<% = xSecond %>_ValueType;

<%'検索用パラメータ'%>
var agBumonSearch<% = xSecond %>_DispMaxCnt;
var agBumonSearch<% = xSecond %>_CodeFrom;
var agBumonSearch<% = xSecond %>_CodeTo;
var agBumonSearch<% = xSecond %>_Name;
var agBumonSearch<% = xSecond %>_SelKigyoCd;
var agBumonSearch<% = xSecond %>_SelTenpo;
var agBumonSearch<% = xSecond %>_ValueKigyoCd;
var agBumonSearch<% = xSecond %>_ValueTenpoCd;
var agBumonSearch<% = xSecond %>_BumonKitenDate;


$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'部門検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agBumonSearch<% = xSecond %>_Id_SelectBox       = "idBumonSelector";
		agBumonSearch<% = xSecond %>_Id_KigyoSelect     = "";
		agBumonSearch<% = xSecond %>_Id_TenpoSelect     = "";
		agBumonSearch<% = xSecond %>_FlagNoSelect       = "0";
		agBumonSearch<% = xSecond %>_EnableNoConfig     = "0";
		agBumonSearch<% = xSecond %>_NoDataToNoConfig   = "0";
		agBumonSearch<% = xSecond %>_OneDataAutoSelected= "0";
		agBumonSearch<% = xSecond %>_ValueType		 = "<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>";
        agBumonSearch<% = xSecond %>_ValueKigyoCd       = "0";
        agBumonSearch<% = xSecond %>_ValueTenpoCd       = "0";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agBumonSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agBumonSearch<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".Id_TenpoSelect").size()  != 0) {agBumonSearch<% = xSecond %>_Id_TenpoSelect  = $(this).children(".Id_TenpoSelect").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agBumonSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
			agBumonSearch<% = xSecond %>_Id_TenpoSelect = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
		}		
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
			agBumonSearch<% = xSecond %>_FlagNoSelect = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
		}
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_EnableNoConfig").size() != 0) {
			agBumonSearch<% = xSecond %>_EnableNoConfig = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_EnableNoConfig").val();
		}
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_NoDataToNoConfig").size() != 0) {
			agBumonSearch<% = xSecond %>_NoDataToNoConfig = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_NoDataToNoConfig").val();
		}
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_OneDataAutoSelected").size() != 0) {
			agBumonSearch<% = xSecond %>_OneDataAutoSelected = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_OneDataAutoSelected").val();
		}
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agBumonSearch<% = xSecond %>_ValueType = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
        if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_ValueKigyoCd").size() != 0) {
            agBumonSearch<% = xSecond %>_ValueKigyoCd = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_ValueKigyoCd").val();
        }
        if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_ValueTenpoCd").size() != 0) {
            agBumonSearch<% = xSecond %>_ValueTenpoCd = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_ValueTenpoCd").val();
        }
        if (agBumonSearch<% = xSecond %>_FlagNoSelect == "2") {
            if (!(agBumonSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agBumonSearch<% = xSecond %>_Id_TenpoSelect))) {
                agBumonSearch<% = xSecond %>_FlagNoSelect = "1";
            }
        }
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agBumonSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agBumonSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeBumonSearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idBumonSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
		cfSetTenpoName_BumonSearch<% = xSecond %>(agBumonSearch<% = xSecond %>_Id_TenpoSelect);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateBumonSearch<% = xSecond %>()) {
			cfExecuteBumonSearch<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmBumonSearch<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".BumonSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
        $("#idBumonSearchArea<% = xSecond %>_btnSearch").on("click", xFuncSearch);
        $("#idBumonSearchArea<% = xSecond %>_btnClear").on("click", xFuncClear);
	} else {
		if ($(".BumonSearchAreaOpener<% = xSecond %>").live) {
			$(".BumonSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idBumonSearchArea<% = xSecond %>_btnSearch").live) {
			$("#idBumonSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idBumonSearchArea<% = xSecond %>_btnClear").live) {
			$("#idBumonSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeBumonSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*				: Rev 15.2.19  店舗セレクト連動時のみ選択店舗を表示 by 末永
'************************************************************************
%>
function cfInitializeBumonSearchArea<% = xSecond %>() {
	$("#frmBumonSearch<% = xSecond %>").get()[0].reset();
	$("#idBumonSearchArea<% = xSecond %>_MeisaiWrapper").html("");
	if (!cfIsSingleSelectBox(agBumonSearch<% = xSecond %>_Id_TenpoSelect)) {
		$("#idBumonSearch<% = xSecond %>_trTenpoSelect").css("display","none");
	}
	if (cfIsSingleSelectBox(agBumonSearch<% = xSecond %>_Id_TenpoSelect) && agBumonSearch<% = xSecond %>_Id_TenpoSelect == "") {
		$("#idBumonSearch<% = xSecond %>_trTenpoSelect").css("display","none");
	}
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateBumonSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'************************************************************************
%>
function cfValidateBumonSearch<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idBumonSearch<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idBumonSearch<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idBumonSearch<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idBumonSearch<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idBumonSearch<% = xSecond %>_txtCodeFrom", "idBumonSearch<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idBumonSearch<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idBumonSearch<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteBumonSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*              : Rev 15.1.29  シングル店舗セレクトの考慮漏れバグ修正・「OneDataAutoSelected」オプションを追加 by 吉村
'************************************************************************
%>
function cfExecuteBumonSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idBumonSearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agBumonSearch<% = xSecond %>_DispMaxCnt = $("#idBumonSearch<% = xSecond %>_selDispMaxCnt").val();
		agBumonSearch<% = xSecond %>_CodeFrom   = $("#idBumonSearch<% = xSecond %>_txtCodeFrom").val();
		agBumonSearch<% = xSecond %>_CodeTo     = $("#idBumonSearch<% = xSecond %>_txtCodeTo").val();
		agBumonSearch<% = xSecond %>_Name       = $("#idBumonSearch<% = xSecond %>_txtName").val();
		agBumonSearch<% = xSecond %>_SelKigyoCd = "0";
		agBumonSearch<% = xSecond %>_SelTenpo   = "0";
		agBumonSearch<% = xSecond %>_BumonKitenDate = agSelect_Common_KitenDay;
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agBumonSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agBumonSearch<% = xSecond %>_Id_KigyoSelect)) {
			agBumonSearch<% = xSecond %>_SelKigyoCd = $("#" + agBumonSearch<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択店舗CD取得（店舗選択(シングルセレクト)が存在する場合） '%>
		if (agBumonSearch<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agBumonSearch<% = xSecond %>_Id_TenpoSelect)) {
			agBumonSearch<% = xSecond %>_SelTenpo = $("#" + agBumonSearch<% = xSecond %>_Id_TenpoSelect).val();
		}
		<%' 部門基点日の取得 %>
		if ($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_BumonKitenDate").val()) {
			agBumonSearch<% = xSecond %>_BumonKitenDate = $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox + "_BumonKitenDate").val();
		}
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idBumonSearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_param/bumon/BumonSearch_ajax.asp"
		  , { strSelectId				: agBumonSearch<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agBumonSearch<% = xSecond %>_SelKigyoCd
			, strSelTenpo				: agBumonSearch<% = xSecond %>_SelTenpo
            , lngKigyoCd                : agBumonSearch<% = xSecond %>_ValueKigyoCd
            , lngTenpoCd                : agBumonSearch<% = xSecond %>_ValueTenpoCd
			, intDispMaxCnt				: agBumonSearch<% = xSecond %>_DispMaxCnt
			, intFlgNoSelect			: agBumonSearch<% = xSecond %>_FlagNoSelect
			, intEnableNoConfig			: agBumonSearch<% = xSecond %>_EnableNoConfig
			, intNoDataToNoConfig		: agBumonSearch<% = xSecond %>_NoDataToNoConfig
			, intOneDataAutoSelected	: agBumonSearch<% = xSecond %>_OneDataAutoSelected
			, strBumonKitenDate			: agBumonSearch<% = xSecond %>_BumonKitenDate
			, intValueType				: agBumonSearch<% = xSecond %>_ValueType
			, strCodeFrom				: agBumonSearch<% = xSecond %>_CodeFrom
			, strCodeTo					: agBumonSearch<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agBumonSearch<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agBumonSearch<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: agSelect_Common_Func_EscapeSJIS($("#" + agBumonSearch<% = xSecond %>_Id_SelectBox).val() + "")
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteBumonSearch<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteBumonSearch<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idBumonSearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idBumonSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_BumonSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : シングルセレクトの場合
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'************************************************************************
%>
function cfOnClickLink_BumonSearch<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_BumonSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_BumonSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_BumonSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : マルチセレクトの場合
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_BumonSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idBumonSearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

<%
'************************************************************************
'*  JS関数名    : cfSetTenpoName_BumonSearch
'*  機能概要    : 選択店舗名表示処理
'*  引数        : vId_TenpoSelect : 店舗セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*              : Rev 15.1.29  "選択店舗"のバグ修正 by 吉村
'*				: Rev 15.3.30  2桁以上の店舗CD選択時のバグ修正 by 末永
'************************************************************************
%>
function cfSetTenpoName_BumonSearch<% = xSecond %>(vId_TenpoSelect) {
	var xTenpoName = "";
	var xValueList = $("#" + vId_TenpoSelect).val();
	if (xValueList == undefined) {
		xTenpoName = "<%=Session("BrcName") %>";
	} else {
		if (xValueList[0] == "0") {
			xTenpoName = "選択無し";
		} else {
			if (xValueList instanceof Array) {
				xTenpoName = $("#" + vId_TenpoSelect + " [value='" + xValueList[0] + "']").text() + "　他" + (xValueList.length - 1) + "店舗";				
			} else {
				xTenpoName = $("#" + vId_TenpoSelect + " [value='" + xValueList + "']").text();
			}
		}
	}
	$("#idBumonSearch<% = xSecond %>_lblTenpoSelect").text(xTenpoName);
}

//-->
</script>
<%
End Sub
%>
