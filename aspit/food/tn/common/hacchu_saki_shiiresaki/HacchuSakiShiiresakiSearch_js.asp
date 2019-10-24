<!-- HacchuSakiShiiresakiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuSakiShiiresakiSearch_js.asp
'*  機能概要        : 発注先仕入先検索レイヤー(仕入先発注用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'************************************************************************

Sub csIncludeHacchuSakiShiiresakiSearchHeader_TN(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuSakiShiiresakiSearchHeader_TN()
'*  機能概要    : 発注先仕入先検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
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
var agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField    = "idHacchuSakiShiiresakiText";
var agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_ValueType       = "<% = G_CON_HACCHU_SAKI_SHIIRESAKI_TEXT_VALUE_TYPE_CODE %>";
<%'検索用パラメータ'%>
var agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_DispMaxCnt;
var agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CodeFrom;
var agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CodeTo;
var agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Name;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'発注先仕入先検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTitle = "";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_TextField").size()    != 0) {agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField    = $(this).children(".Id_TextField").val();}
		if ($(this).children(".LayerTitle").size()      != 0) {xLayerTitle = $(this).children(".LayerTitle").text();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop   = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft  = $(this).children(".LayerLeft").val();}
		if ($("#" + agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField + "_ValueType").size() != 0) {
			agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_ValueType = $("#" + agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if ($("#" + agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField).length == 0) {
			alert("デバッグモード警告：'" + agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField + "'がありません");
			return;
		}
		<% End If %>
		if (xLayerTitle == "")  { xLayerTop  = "発注先仕入先" }
		$(".clsHacchuSakiShiiresakiSearchTitle<% = xSecond %>_TN").text(xLayerTitle + "検索");
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN();
		cfOpenPopup<% = xSecond %>("idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateHacchuSakiShiiresakiSearch<% = xSecond %>_TN()) {
			cfExecuteHacchuSakiShiiresakiSearch<% = xSecond %>_TN(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmHacchuSakiShiiresakiSearch<% = xSecond %>_TN").get()[0].reset();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".HacchuSakiShiiresakiSearchAreaOpener<% = xSecond %>_TN", xFuncShowLayer);
		$(document).on("click", "#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_btnSearch", xFuncSearch);
		$(document).on("click", "#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_btnClear", xFuncClear);
	} else {
		if ($(".HacchuSakiShiiresakiSearchAreaOpener<% = xSecond %>_TN").live) {
			$(".HacchuSakiShiiresakiSearchAreaOpener<% = xSecond %>_TN").live("click", xFuncShowLayer);
		}
		if ($("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_btnSearch").live) {
			$("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_btnClear").live) {
			$("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_btnClear").live("click", xFuncClear);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeHacchuSakiShiiresakiSearchArea_TN
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN() {
	$("#frmHacchuSakiShiiresakiSearch<% = xSecond %>_TN").get()[0].reset();
	$("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateHacchuSakiShiiresakiSearch_TN
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfValidateHacchuSakiShiiresakiSearch<% = xSecond %>_TN() {
	var $txtCodeFrom = $("#idHacchuSakiShiiresakiSearch<% = xSecond %>_TN_txtCodeFrom");
	var $txtCodeTo   = $("#idHacchuSakiShiiresakiSearch<% = xSecond %>_TN_txtCodeTo");
	var $txtName     = $("#idHacchuSakiShiiresakiSearch<% = xSecond %>_TN_txtName");
	<%'コード(From)・検証 '%>
	cfValidateSQL_jQueryObj($txtCodeFrom);
	cfConvertToHankaku_jQueryObj($txtCodeFrom);
	if (!cfValidateIsSyokuzaiCd_jQueryObj($txtCodeFrom,"",true)) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($txtCodeFrom,20)) {
		return;
	}
	<%'コード(To)・検証 '%>
	cfValidateSQL_jQueryObj($txtCodeTo);
	cfConvertToHankaku_jQueryObj($txtCodeTo);
	if (!cfValidateIsSyokuzaiCd_jQueryObj($txtCodeTo,"",true)) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($txtCodeTo,20)) {
		return;
	}
	<%'コード(From・To)・大小比較 '%>
	if (!cfValidateNumCompare_jQueryObj($txtCodeFrom, $txtCodeTo)) {
		return false;
	}
	<%'名称・検証 '%>
	cfValidateSQL_jQueryObj($txtName);
	if (!cfValidateZenkakuLength_jQueryObj($txtName,50)) {
		return;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteHacchuSakiShiiresakiSearch_TN
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfExecuteHacchuSakiShiiresakiSearch<% = xSecond %>_TN(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_DispMaxCnt = $("#idHacchuSakiShiiresakiSearch<% = xSecond %>_TN_selDispMaxCnt").val();
		agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CodeFrom   = $("#idHacchuSakiShiiresakiSearch<% = xSecond %>_TN_txtCodeFrom").val();
		agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CodeTo     = $("#idHacchuSakiShiiresakiSearch<% = xSecond %>_TN_txtCodeTo").val();
		agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Name       = $("#idHacchuSakiShiiresakiSearch<% = xSecond %>_TN_txtName").val();
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_MeisaiWrapper").load
		(  "../../tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch_ajax.asp"
		  , { strTextFieldId			: agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intDispMaxCnt				: agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_DispMaxCnt
			, strCodeFrom				: agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CodeFrom
			, strCodeTo					: agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CodeTo
			, strName					: agSelect_Common_Func_EscapeSJIS(agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Name)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, strSelectedVal			: $("#" + agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_Id_TextField).val() + ""
			, strSecond					: "<% = xSecond %>"
			, intValueType				: agHacchuSakiShiiresakiSearch<% = xSecond %>_TN_ValueType
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CallBack(text, status);}
		);
}
function cfExecuteHacchuSakiShiiresakiSearch<% = xSecond %>_TN_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idHacchuSakiShiiresakiSearchArea<% = xSecond %>_TN_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_HacchuSakiShiiresakiSearch_TN
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdText : テキスト検索のID
'*              : vCode   : コード値
'*              : vFunc   : テキスト変更時の後処理関数
'*              : vValue  : 発注先仕入先CDの値
'*  備考        : 発注先仕入先がシングルセレクトの場合
'*  更新履歴    : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfOnClickLink_HacchuSakiShiiresakiSearch<% = xSecond %>_TN(vIdText, vCode, vFunc, vValue) {
	$("#" + vIdText).val(vCode);
	vFunc(vValue);
	cfClosePopup<% = xSecond %>();
}
//-->
</script>
<%
End Sub
%>
