<!-- Shiiresaki_thf020_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf020_Search_js.asp
'*  機能概要        : 仕入先検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.12.26 新規作成 by 田坂
'*                  : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
'************************************************************************

Sub csIncludeShiiresaki_thf020_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresaki_thf020_SearchHeader_Param()
'*  機能概要    : 仕入先検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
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
var agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox   = "idShiiresaki_thf020_Selector";
var agShiiresaki_thf020_Search<% = xSecond %>_Id_KigyoSelect = "";
var agShiiresaki_thf020_Search<% = xSecond %>_Id_TenpoSelect = "";
var agShiiresaki_thf020_Search<% = xSecond %>_Id_ShiiresakiGroupSelect = "";
var agShiiresaki_thf020_Search<% = xSecond %>_FlagNoSelect = "1";
<%'検索用パラメータ'%>
var agShiiresaki_thf020_Search<% = xSecond %>_DispMaxCnt;
var agShiiresaki_thf020_Search<% = xSecond %>_DataType;
var agShiiresaki_thf020_Search<% = xSecond %>_CodeFrom;
var agShiiresaki_thf020_Search<% = xSecond %>_CodeTo;
var agShiiresaki_thf020_Search<% = xSecond %>_Name;
var agShiiresaki_thf020_Search<% = xSecond %>_SelKigyoCd = "0";
var agShiiresaki_thf020_Search<% = xSecond %>_SelTenpo = "0";
var agShiiresaki_thf020_Search<% = xSecond %>_SelShiiresakiGroup = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox   = "idShiiresaki_thf020_Selector";
		agShiiresaki_thf020_Search<% = xSecond %>_Id_KigyoSelect = "";
		agShiiresaki_thf020_Search<% = xSecond %>_Id_TenpoSelect = "";
		agShiiresaki_thf020_Search<% = xSecond %>_Id_ShiiresakiGroupSelect = "";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()   != 0) {agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox   = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size() != 0) {agShiiresaki_thf020_Search<% = xSecond %>_Id_KigyoSelect = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()       != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()      != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agShiiresaki_thf020_Search<% = xSecond %>_Id_KigyoSelect = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}
		if ($("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").size() != 0) {
			agShiiresaki_thf020_Search<% = xSecond %>_Id_TenpoSelect = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_IdTenpoSelect").val();
		}
		if ($("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_IdShiiresakiGroupSelect").size() != 0) {
			agShiiresaki_thf020_Search<% = xSecond %>_Id_ShiiresakiGroupSelect = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_IdShiiresakiGroupSelect").val();
		}
		if ($("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").size() != 0) {
			agShiiresaki_thf020_Search<% = xSecond %>_FlagNoSelect = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_FlagNoSelect").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeShiiresaki_thf020_SearchArea<% = xSecond %>();

		if ($("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_DataType").size() != 0) {
			var xSelectBoxDataType = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox + "_DataType").val();
			switch (xSelectBoxDataType) {
			case "<% = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI %>":
				$("#rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI%>").prop("checked", true);
				$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_trDataType").hide();
				break;
			case "<% = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU %>":
				$("#rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU%>").prop("checked", true);
				$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_trDataType").hide();
				break;
			default:
				$("#rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL%>").prop("checked", true);
				$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_trDataType").show();
				break;
			}
		}
		cfOpenPopup<% = xSecond %>("idShiiresaki_thf020_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateShiiresaki_thf020_Search<% = xSecond %>()) {
			cfExecuteShiiresaki_thf020_Search<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmShiiresaki_thf020_Search<% = xSecond %>").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".Shiiresaki_thf020_SearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idShiiresaki_thf020_SearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idShiiresaki_thf020_SearchArea<% = xSecond %>_btnClear", xFuncClear);
	} else {
		if ($(".Shiiresaki_thf020_SearchAreaOpener<% = xSecond %>").live) {
			$(".Shiiresaki_thf020_SearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idShiiresaki_thf020_SearchArea<% = xSecond %>_btnSearch").live) {
			$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idShiiresaki_thf020_SearchArea<% = xSecond %>_btnClear").live) {
			$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeShiiresaki_thf020_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'************************************************************************
%>
function cfInitializeShiiresaki_thf020_SearchArea<% = xSecond %>() {
	$("#frmShiiresaki_thf020_Search<% = xSecond %>").get()[0].reset();
	$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateShiiresaki_thf020_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'************************************************************************
%>
function cfValidateShiiresaki_thf020_Search<% = xSecond %>() {
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idShiiresaki_thf020_Search<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) '%>
	if (!cfValidateIsCode_ById("idShiiresaki_thf020_Search<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idShiiresaki_thf020_Search<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) '%>
	if (!cfValidateIsCode_ById("idShiiresaki_thf020_Search<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idShiiresaki_thf020_Search<% = xSecond %>_txtCodeFrom", "idShiiresaki_thf020_Search<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idShiiresaki_thf020_Search<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idShiiresaki_thf020_Search<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteShiiresaki_thf020_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
'************************************************************************
%>
function cfExecuteShiiresaki_thf020_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idShiiresaki_thf020_SearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agShiiresaki_thf020_Search<% = xSecond %>_DispMaxCnt = $("#idShiiresaki_thf020_Search<% = xSecond %>_selDispMaxCnt").val();
		agShiiresaki_thf020_Search<% = xSecond %>_DataType   = $("input[name='rdoShiiresaki_thf020_Search<% = xSecond %>_DataType']:checked").val();
		agShiiresaki_thf020_Search<% = xSecond %>_CodeFrom   = $("#idShiiresaki_thf020_Search<% = xSecond %>_txtCodeFrom").val();
		agShiiresaki_thf020_Search<% = xSecond %>_CodeTo     = $("#idShiiresaki_thf020_Search<% = xSecond %>_txtCodeTo").val();
		agShiiresaki_thf020_Search<% = xSecond %>_Name       = $("#idShiiresaki_thf020_Search<% = xSecond %>_txtName").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agShiiresaki_thf020_Search<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agShiiresaki_thf020_Search<% = xSecond %>_Id_KigyoSelect)) {
			agShiiresaki_thf020_Search<% = xSecond %>_SelKigyoCd = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_KigyoSelect).val();
		}
		<%' 選択店舗Index取得（店舗選択(シングルセレクト)が存在する場合） '%>
		if (agShiiresaki_thf020_Search<% = xSecond %>_Id_TenpoSelect != "" && cfIsSingleSelectBox(agShiiresaki_thf020_Search<% = xSecond %>_Id_TenpoSelect)) {
			agShiiresaki_thf020_Search<% = xSecond %>_SelTenpo = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_TenpoSelect).val();
		}
		<%' 選択仕入先グループCD取得（仕入先グループ選択(シングルセレクト)が存在する場合） '%>
		if (agShiiresaki_thf020_Search<% = xSecond %>_Id_ShiiresakiGroupSelect != "" && cfIsSingleSelectBox(agShiiresaki_thf020_Search<% = xSecond %>_Id_ShiiresakiGroupSelect)) {
			agShiiresaki_thf020_Search<% = xSecond %>_SelShiiresakiGroup = $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_ShiiresakiGroupSelect).val();
		}
	}
	
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();

	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search_ajax.asp"
		  , { strSelectId				: agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: agShiiresaki_thf020_Search<% = xSecond %>_SelKigyoCd
			, strSelTenpoIndex			: agShiiresaki_thf020_Search<% = xSecond %>_SelTenpo
			, lngShiiresakiGroup		: agShiiresaki_thf020_Search<% = xSecond %>_SelShiiresakiGroup
			, intFlgNoSelect			: agShiiresaki_thf020_Search<% = xSecond %>_FlagNoSelect
			, intDispMaxCnt				: agShiiresaki_thf020_Search<% = xSecond %>_DispMaxCnt
			, intDataType				: agShiiresaki_thf020_Search<% = xSecond %>_DataType
			, strCodeFrom				: agShiiresaki_thf020_Search<% = xSecond %>_CodeFrom
			, strCodeTo					: agShiiresaki_thf020_Search<% = xSecond %>_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agShiiresaki_thf020_Search<% = xSecond %>_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, blnMultipleFlg			: $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox).prop("multiple")
			, strSelectedVal			: $("#" + agShiiresaki_thf020_Search<% = xSecond %>_Id_SelectBox).val() + ""
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"

		    , intTenpoCD                      : <% = apintReqTenpoCD %>                       //店舗CD
		    , strKijunbi                      : '<% = apstrReqHatchuSoteibi %>'               //基準日
            , strWorkCreateDateTime_THF100    : '<% = apstrReqWorkCreateDateTime_THF100 %>'   //発注状況一覧ワーク作成日時
			}
		  , function(text, status) {cfExecuteShiiresaki_thf020_Search<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteShiiresaki_thf020_Search<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idShiiresaki_thf020_SearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idShiiresaki_thf020_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_Shiiresaki_thf020_Search
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue    : セレクト用の値
'*  備考        : 仕入先がシングルセレクトの場合
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'************************************************************************
%>
function cfOnClickLink_Shiiresaki_thf020_Search<% = xSecond %>(vIdSelect, vValue) {
	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_Shiiresaki_thf020_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg      : チェックされた場合true, チェック解除された場合false
'*              : vValue    : チェックボックスのvalue値
'*  備考        : 仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 15.3.18  common_js.aspの関数で共通化 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_Shiiresaki_thf020_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg, vValue) {
    cfOnChangeCheckBox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, vValue);
}
<%
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_Shiiresaki_thf020_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 仕入先がマルチセレクトの場合
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 15.3.18  表示外の選択状態まで変わってしまうバグの修正 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_Shiiresaki_thf020_SearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
    cfChangeAllCheckbox_SearchMultiSelect($("#" + vIdSelect), $("#idOption0_" + vIdSelect), vFlg, $("#idShiiresaki_thf020_SearchArea<% = xSecond %>_MeisaiTable").find("input.chk_" + vIdSelect));
}

//-->
</script>
<%
End Sub
%>
