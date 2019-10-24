<!-- ShiiresakiHacchuShokuzaiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuShokuzaiSearch_js.asp
'*  機能概要        : 仕入先発注食材検索レイヤー(仕入先発注用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************

Sub csIncludeShiiresakiHacchuShokuzaiSearchHeader_TN(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresakiHacchuShokuzaiSearchHeader_TN()
'*  機能概要    : 仕入先発注食材検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番目のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000
'(コード入力最大値)
Const X_CON_MAX_CODE_MULTIPLE = 200


'■変数（HTMLのID）
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
	
	Call csIncludeCommon_Param()
	
	'業者大分類セレクトボックスを利用
	Call csIncludeGyoshaDaiBunruiSelectHeader_TN("idShiiresakiHacchuShokuzaiSearch" & xSecond & "_TN_intDaiBunrui", apblnConst_DebugMode)
	'業者中分類セレクトボックスを利用
	Call csIncludeGyoshaChuBunruiSelectHeader_TN("idShiiresakiHacchuShokuzaiSearch" & xSecond & "_TN_intChuBunrui", apblnConst_DebugMode)
	'業者小分類セレクトボックスを利用
	Call csIncludeGyoshaShoBunruiSelectHeader_TN("idShiiresakiHacchuShokuzaiSearch" & xSecond & "_TN_intShoBunrui", apblnConst_DebugMode)
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField           = "idShiiresakiHacchuShokuzaiText";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NohinsakiKigyo    = "";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ValueType            = "<% = G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_TEXT_VALUE_TYPE_CODE %>";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ExistLabel           = "1";  <%'連動するラベルの有無 Default:1(連動ラベルあり)%>
<%'検索用パラメータ'%>
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DispMaxCnt;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_NohinsakiKigyo;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeFrom;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeTo;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCode;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeMethod;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiName;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DaibunruiCode;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ChubunruiCode;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShobunruiCode;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeFrom;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTo;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCode;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeMethod;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_KeyWord;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_IncludeDisconFlg;



$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'仕入先発注企業検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTitle = "";
		var xOpenerId   = $(this).attr("id"); <%'検索レイヤー起動元Id %>
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($("#"+ xOpenerId +"_Id_TextField").size()         != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField        = $("#"+ xOpenerId +"_Id_TextField").val();}
		if ($("#"+ xOpenerId +"_Id_NohinsakiKigyo").size()  != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NohinsakiKigyo = $("#"+ xOpenerId +"_Id_NohinsakiKigyo").val();}
		if ($("#"+ xOpenerId +"_LayerTitle").size()         != 0) {xLayerTitle = $("#"+ xOpenerId +"_LayerTitle").text();}
		if ($("#"+ xOpenerId +"_LayerTop").size()           != 0) {xLayerTop   = $("#"+ xOpenerId +"_LayerTop").val();}
		if ($("#"+ xOpenerId +"_LayerLeft").size()          != 0) {xLayerLeft  = $("#"+ xOpenerId +"_LayerLeft").val();}
		if ($("#"+ xOpenerId +"_ExistLabel").size()         != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ExistLabel  = $("#"+ xOpenerId +"_ExistLabel").val();}
		<% If vblnDebugMode Then %>
		if ($("#"+agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField).size()==0) {
			alert("デバッグモード警告：'" + agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField + "'がありません");
			return;
		}
		<% End If %>
		if (xLayerTitle == "")  { xLayerTitle  = "食材" }
		$(".clsShiiresakiHacchuShokuzaiSearchTitle<% = xSecond %>_TN").text(xLayerTitle + "検索");
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		if (agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NohinsakiKigyo != ""){$(".NohinsakiShitei").show();}
		cfInitializeShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN();
		cfOpenPopup<% = xSecond %>("idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN()) {
			cfExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN").get()[0].reset();
		csChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(1,"<%=G_CON_SHITEI_METHOD_VALUE %>");
		csChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(2,"<%=G_CON_SHITEI_METHOD_VALUE %>");
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".ShiiresakiHacchuShokuzaiSearchAreaOpener<% = xSecond %>_TN", xFuncShowLayer);
		$(document).on("click", "#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnSearch", xFuncSearch);
		$(document).on("click", "#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnClear", xFuncClear);
	} else {
		if ($(".ShiiresakiHacchuShokuzaiSearchAreaOpener<% = xSecond %>_TN").live) {
			$(".ShiiresakiHacchuShokuzaiSearchAreaOpener<% = xSecond %>_TN").live("click", xFuncShowLayer);
		}
		if ($("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnSearch").live) {
			$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnClear").live) {
			$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnClear").live("click", xFuncClear);
		}
	}
})
<%
'************************************************************************
'*  JS関数名    : csChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : jrdoType  :ラジオボタンのタイプ【1:仕入先CD指定 2:食材CD指定】
'*              : jrdoVal   :ラジオボタンの値
'*  備考        : 無し
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function csChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(jrdoType,jrdoVal) {    
    var xTempTextName;
    
    switch (jrdoType){
        case 1:   <%'仕入先コード %>
            xTempTextName = "ShiiresakiCode";
            break;
        case 2:     <%'食材コード %>
            xTempTextName = "ShokuzaiCode";
            break;
    }
		
	switch (jrdoVal) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName + "From").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName + "To").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName ).prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_" + xTempTextName + "TextArea").hide();
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_" + xTempTextName + "Text").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName + "From").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName + "To").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName ).prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_" + xTempTextName + "Text").hide();
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_" + xTempTextName + "TextArea").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName + "From").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName + "To").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_str" + xTempTextName ).prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_" + xTempTextName + "TextArea").hide();
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_" + xTempTextName + "Text").show();
		break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : cfInitializeShiiresakiHacchuShokuzaiSearchArea_TN
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function cfInitializeShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN() {
	$("#frmShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN").get()[0].reset();
	$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_MeisaiWrapper").html("");
	csChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(1,"<%=G_CON_SHITEI_METHOD_VALUE%>");
	csChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(2,"<%=G_CON_SHITEI_METHOD_VALUE%>");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateShiiresakiHacchuShokuzaiSearch_TN
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function cfValidateShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN() {
	var $xObj;
	var $xObj2;
	var xMethod;
	<%'仕入先コード：コードチェック・半角文字数チェック(20)・大小比較チェック %>
	xMethod = $("#frmShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN input[name=intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiCodeFrom");
		$xObj2 = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiCodeTo");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 20)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			cfConvertToHankaku_jQueryObj($xObj2);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
		            csFocus($xObj);
		            return false;
		        }
	        }
		} else {
			$xObj2.val("");
		}
		break;
	case "<% = G_CON_SHITEI_METHOD_MULTIPLE %>":
		$xObj = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiCode");
		$xObj2 = $("#strShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeTemp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		var xArray = $xObj.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
					csFocus($xObj);
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
					csFocus($xObj);
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = X_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = X_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			csFocus($xObj);
			return false;
		}
		$xObj.val(xArray.join("\n"));
		break;
	}
	
	<%'仕入先名称・検証 '%>
	$xObj = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj,50)) {
		return;
	}
	
	
	<%'食材コード：コードチェック・半角文字数チェック(20)・大小比較チェック %>
	xMethod = $("#frmShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN input[name=intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeFrom");
		$xObj2 = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeTo");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 20)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			cfConvertToHankaku_jQueryObj($xObj2);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
		            csFocus($xObj);
		            return false;
		        }
	        }
		} else {
			$xObj2.val("");
		}
		break;
	case "<% = G_CON_SHITEI_METHOD_MULTIPLE %>":
		$xObj = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCode");
		$xObj2 = $("#strShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTemp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		var xArray = $xObj.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
					csFocus($xObj);
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
					csFocus($xObj);
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = X_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = X_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			csFocus($xObj);
			return false;
		}
		$xObj.val(xArray.join("\n"));
		break;
	}
	
	<%'キーワード・検証 '%>
	$xObj = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strKeyWord");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj,100)) {
		return;
	}
	
	return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteShiiresakiHacchuShokuzaiSearch_TN
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev17.1.6  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
function cfExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DispMaxCnt           = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_selDispMaxCnt").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeFrom   = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiCodeFrom").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeTo     = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiCodeTo").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCode       = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiCode").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeMethod = $("input[name='intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeShiteiMethod']:checked").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiName       = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShiiresakiName").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DaibunruiCode        = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intDaiBunrui").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ChubunruiCode        = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intChuBunrui").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShobunruiCode        = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intShoBunrui").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeFrom     = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeFrom").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTo       = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeTo").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCode         = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCode").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeMethod   = $("input[name='intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod']:checked").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_KeyWord              = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strKeyWord").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun       = $("input[name='intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun']:checked").val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_IncludeDisconFlg     = $("#blnShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_IncludeDiscon:checked").val();
		<%'納品先企業CD取得(企業選択(単一選択フォームアイテム)が存在する場合) %>
		if (agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NohinsakiKigyo !="" && cfIsSingleFormItem(agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NohinsakiKigyo)){
		    agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_NohinsakiKigyo = $("#" + agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NohinsakiKigyo).val();
		}
		
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_MeisaiWrapper").load
		(  "../../tn/common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch_ajax.asp"
		  , { strTextFieldId			: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
            , intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, strKitenDay               : agSelect_Common_KitenDay
			, intDispMaxCnt				: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DispMaxCnt
			, lngNohinsakiKigyo		    : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_NohinsakiKigyo
			, intExistLabel             : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ExistLabel
			, strShiiresakiCodeFrom		: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeFrom
			, strShiiresakiCodeTo		: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeTo
			, strShiiresakiCode			: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCode
			, intShiiresakiCodeMethod   : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiCodeMethod
			, strShiiresakiName			: agSelect_Common_Func_EscapeSJIS(agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShiiresakiName)
			, intDaibunrui              : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DaibunruiCode
			, intChubunrui              : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ChubunruiCode
			, intShobunrui              : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShobunruiCode
			, strShokuzaiCodeFrom		: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeFrom
			, strShokuzaiCodeTo		    : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTo
			, strShokuzaiCode			: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCode
			, intShokuzaiCodeMethod     : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeMethod
			, strKeyWord                : agSelect_Common_Func_EscapeSJIS(agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_KeyWord)
			, intOrderBookKubun         : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun
			, intIncludeDisconFlg       : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_IncludeDisconFlg
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_CallBack(text, status);}
		);
}
function cfExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_ShiiresakiHacchuShokuzaiSearch_TN
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdText : テキスト検索のID
'*              : vCode   : コード値
'*              : vFunc   : テキスト変更時の後処理関数
'*              : vValue  : 発注先仕入先CDの値
'*  備考        : 
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function cfOnClickLink_ShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN(vIdText, vCode, vFunc, vValue) {
	$("#" + vIdText).val(vCode);
	if (vFunc !=-999){
	    vFunc(vValue);
	}
	cfClosePopup<% = xSecond %>();
}

//-->
</script>
<%
End Sub
%>
