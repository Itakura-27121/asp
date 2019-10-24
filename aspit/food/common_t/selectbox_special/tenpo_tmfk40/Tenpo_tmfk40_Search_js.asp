<!-- Tenpo_tmfk40_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tmfk40_Search_js.asp
'*  機能概要        : 店舗検索レイヤー共通Javascript処理
'*  備考            : common_t\selectbox_param\tenpo配下から利用
'*  更新履歴        : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

Sub csIncludeTenpo_tmfk40_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpo_tmfk40_SearchHeader_Param()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
var agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox    = "idTenpoSelector";
var agTenpo_tmfk40_Search<% = xSecond %>_Id_KigyoSelect  = "";
var agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect = "";
var agTenpo_tmfk40_Search<% = xSecond %>_ValueTypeGyotai = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";

<%'検索用パラメータ'%>
var agTenpo_tmfk40_Search<% = xSecond %>_DispMaxCnt;
var agTenpo_tmfk40_Search<% = xSecond %>_CodeFrom;
var agTenpo_tmfk40_Search<% = xSecond %>_CodeTo;
var agTenpo_tmfk40_Search<% = xSecond %>_Name;
var agTenpo_tmfk40_Search<% = xSecond %>_SelKigyoCd    = "0";
var agTenpo_tmfk40_Search<% = xSecond %>_SelGyotai  = "0";
var agTenpo_tmfk40_Search<% = xSecond %>_SelTenpo  = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'店舗検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox    = "idTenpoSelector";
		agTenpo_tmfk40_Search<% = xSecond %>_Id_KigyoSelect  = "";
		agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect  = "";
		agTenpo_tmfk40_Search<% = xSecond %>_Id_TenpoSelect  = "";
		agTenpo_tmfk40_Search<% = xSecond %>_ValueTypeGyotai = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agTenpo_tmfk40_Search<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agTenpo_tmfk40_Search<% = xSecond %>_Id_KigyoSelect = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").size() != 0) {
			agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox + "_IdGyotaiSelect").val();
		}
		if ($("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect + "_ValueType").size() != 0) {
			agTenpo_tmfk40_Search<% = xSecond %>_ValueTypeGyotai = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeTenpo_tmfk40_SearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idTenpo_tmfk40_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateTenpo_tmfk40_Search<% = xSecond %>()) {
			cfExecuteTenpo_tmfk40_Search<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmTenpo_tmfk40_Search<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".Tenpo_tmfk40_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idTenpo_tmfk40_SearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idTenpo_tmfk40_SearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
        if ($(".Tenpo_tmfk40_SearchAreaOpener<% = xSecond %>").live) {
            $(".Tenpo_tmfk40_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
        }
        if ($("#idTenpo_tmfk40_SearchArea<% = xSecond %>_btnSearch").live) {
            $("#idTenpo_tmfk40_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idTenpo_tmfk40_SearchArea<% = xSecond %>_btnClear").live) {
            $("#idTenpo_tmfk40_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeTenpo_tmfk40_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function cfInitializeTenpo_tmfk40_SearchArea<% = xSecond %>() {
	$("#frmTenpo_tmfk40_Search<% = xSecond %>").get()[0].reset();
	$("#idTenpo_tmfk40_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateTenpo_tmfk40_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function cfValidateTenpo_tmfk40_Search<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idTenpo_tmfk40_Search<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idTenpo_tmfk40_Search<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idTenpo_tmfk40_Search<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idTenpo_tmfk40_Search<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idTenpo_tmfk40_Search<% = xSecond %>_txtCodeFrom", "idTenpo_tmfk40_Search<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idTenpo_tmfk40_Search<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idTenpo_tmfk40_Search<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteTenpo_tmfk40_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function cfExecuteTenpo_tmfk40_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idTenpo_tmfk40_SearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agTenpo_tmfk40_Search<% = xSecond %>_DispMaxCnt = $("#idTenpo_tmfk40_Search<% = xSecond %>_selDispMaxCnt").val();
		agTenpo_tmfk40_Search<% = xSecond %>_CodeFrom   = $("#idTenpo_tmfk40_Search<% = xSecond %>_txtCodeFrom").val();
		agTenpo_tmfk40_Search<% = xSecond %>_CodeTo     = $("#idTenpo_tmfk40_Search<% = xSecond %>_txtCodeTo").val();
		agTenpo_tmfk40_Search<% = xSecond %>_Name       = $("#idTenpo_tmfk40_Search<% = xSecond %>_txtName").val();
		<%' 選択店舗CD取得（店舗選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tmfk40_Search<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agTenpo_tmfk40_Search<% = xSecond %>_Id_TenpoSelect)) {
		    agTenpo_tmfk40_Search<% = xSecond %>_SelTenpo  = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_TenpoSelect).val();
		}
		 <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tmfk40_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpo_tmfk40_Search<% = xSecond %>_Id_KigyoSelect)) {
			agTenpo_tmfk40_Search<% = xSecond %>_SelKigyoCd = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
		if (agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect != "" && cfIsSingleSelectBox(agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect)) {
			agTenpo_tmfk40_Search<% = xSecond %>_SelGyotai = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_GyotaiSelect).val();
			switch (agTenpo_tmfk40_Search<% = xSecond %>_ValueTypeGyotai) {
			case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
				break;
			case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
				if (agTenpo_tmfk40_Search<% = xSecond %>_SelGyotai.length >= 8) {
					agTenpo_tmfk40_Search<% = xSecond %>_SelGyotai = agTenpo_tmfk40_Search<% = xSecond %>_SelGyotai.substring(8) - 0;
				}
				break;
			}
		}
	}
	
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	var xTenpoKubun = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
	if (xTenpoKubun == undefined || xTenpoKubun == "") {
		xTenpoKubun = agSelect_Common_TenpoKubun;	
	}
	
	//対象外となる元店舗を取得
	var xTaishogaiTenpo = $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
	
	if (xTaishogaiTenpo == undefined || xTaishogaiTenpo == "") {
		xTaishogaiTenpo = "0";
	}else{
	    xTaishogaiTenpo = $("#" + xTaishogaiTenpo).val();
	}


	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idTenpo_tmfk40_SearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/tenpo_tmfk40/Tenpo_tmfk40_Search_ajax.asp"
		  , { strSelectId				: agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: xTenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agTenpo_tmfk40_Search<% = xSecond %>_SelKigyoCd
			, strSelGyotai				: agTenpo_tmfk40_Search<% = xSecond %>_SelGyotai
			, intDispMaxCnt				: agTenpo_tmfk40_Search<% = xSecond %>_DispMaxCnt
			, strCodeFrom				: agTenpo_tmfk40_Search<% = xSecond %>_CodeFrom
			, strCodeTo					: agTenpo_tmfk40_Search<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agTenpo_tmfk40_Search<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agTenpo_tmfk40_Search<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, lngSelTenpo				: xTaishogaiTenpo
			}
		  , function(text, status) {cfExecuteTenpo_tmfk40_Search<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteTenpo_tmfk40_Search<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idTenpo_tmfk40_SearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idTenpo_tmfk40_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Tenpo_tmfk40_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function cfOnClickLink_Tenpo_tmfk40_Search<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Tenpo_tmfk40_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function cfOnChangeCheckBox_Tenpo_tmfk40_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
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
'*  JS関数名    : cfChangeAllCheckbox_Tenpo_tmfk40_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 店舗がマルチセレクトの場合
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function cfChangeAllCheckbox_Tenpo_tmfk40_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
	if (vFlg) {
		$("#idTenpo_tmfk40_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", true);
		$("#" + vIdSelect).find("option").prop("selected", true);
		$("#idOption0_" + vIdSelect).prop("selected", false);
	} else {
		$("#idTenpo_tmfk40_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect).prop("checked", false);
		$("#" + vIdSelect).find("option").prop("selected", false);
		$("#idOption0_" + vIdSelect).prop("selected", true);
	}
}

//-->
</script>
<%
End Sub
%>
