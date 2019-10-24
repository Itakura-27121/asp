<!-- ShiiresakiHacchuShokuzaiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuShokuzaiSearch_js.asp
'*  機能概要        : 仕入先発注食材検索レイヤー(仕入先発注用)共通Javascript処理
'*  備考            : tn\common配下の食材検索共通関数から複写して作成
'*  更新履歴        : Rev 14.5.29　新規作成 by森川
'************************************************************************
'■定数（値の持ち方）
Const G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_TEXT_VALUE_TYPE_CODE				= 0		'仕入先食材CD

Sub asIncludeShiiresakiHacchuShokuzaiSearchHeader_TNF070(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeShiiresakiHacchuShokuzaiSearchHeader_TNF070()
'*  機能概要    : 仕入先発注食材検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番目のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　Edge対応分修正 by 藤本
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
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField             = "idShiiresakiHacchuShokuzaiText";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NouhinsakiKigyo        = "lngShiiresakiHacchuKigyo";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_HacchusakiShiiresaki  = "lngHacchuSakiShiiresaki";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_Nouhinbi               = "idShokuzaiSearchNouhinbi";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_WorkCreateDate        = "strWorkCreateDate";
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ValueType                = "<% = G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_TEXT_VALUE_TYPE_CODE %>";
<%'検索用パラメータ'%>
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_WorkCreateDate;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DispMaxCnt;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_NouhinsakiKigyo;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_HacchusakiShiiresaki;
var agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Nouhinbi;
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
		var xNouhinsakiLbl = "";    <%'納品先表示名称 %>
		var xHacchusakiLbl = "";    <%'発注先表示名称 %>
		var xNouhinbi_W = "";       <%'納品曜日 %>
		
		var xOpenerId   = $(this).attr("id"); <%'検索レイヤー起動元Id %>
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($("#"+ xOpenerId +"_Id_TextField").size()         != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField        = $("#"+ xOpenerId +"_Id_TextField").val();}
		if ($("#"+ xOpenerId +"_Id_NouhinsakiKigyo").size()  != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NouhinsakiKigyo = $("#"+ xOpenerId +"_Id_NouhinsakiKigyo").val();}
		if ($("#"+ xOpenerId +"_Id_HacchusakiShiiresaki").size()  != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_HacchusakiShiiresaki = $("#"+ xOpenerId +"_Id_HacchusakiShiiresaki").val();}
		if ($("#"+ xOpenerId +"_Id_Nouhinbi").size()  != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_Nouhinbi = $("#"+ xOpenerId +"_Id_Nouhinbi").val();}
		if ($("#"+ xOpenerId +"_Id_WorkCreateDate").size()  != 0) {agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_WorkCreateDate = $("#"+ xOpenerId +"_Id_WorkCreateDate").val();}
		if ($("#"+ xOpenerId +"_LayerTitle").size()         != 0) {xLayerTitle = $("#"+ xOpenerId +"_LayerTitle").text();}
		if ($("#"+ xOpenerId +"_NouhinsakiLbl").size()         != 0) {xNouhinsakiLbl = $("#"+ xOpenerId +"_NouhinsakiLbl").val();}
		if ($("#"+ xOpenerId +"_HacchusakiLbl").size()         != 0) {xHacchusakiLbl = $("#"+ xOpenerId +"_HacchusakiLbl").val();}
		if ($("#"+ xOpenerId +"_LayerTop").size()           != 0) {xLayerTop   = $("#"+ xOpenerId +"_LayerTop").val();}
		if ($("#"+ xOpenerId +"_LayerLeft").size()          != 0) {xLayerLeft  = $("#"+ xOpenerId +"_LayerLeft").val();}
		<% If vblnDebugMode Then %>
		if ($("#"+agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField).size()==0) {
			alert("デバッグモード警告：'" + agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField + "'がありません");
			return;
		}
		<% End If %>
		if (xLayerTitle == "")  { xLayerTitle  = "明細追加食材" }
		$(".clsShiiresakiHacchuShokuzaiSearchTitle<% = xSecond %>_TN").text(xLayerTitle + "検索");
		<%'伝票ヘッダ情報の設定 %>
		$("#idTNF070_ShokuzaiSearch_NouhinsakiKigyoLbl").text(xNouhinsakiLbl);
		$("#idTNF070_ShokuzaiSearch_HacchusakiShiiresakiLbl").text(xHacchusakiLbl);
		<%'納品日から曜日の取得 %>
		var xdate = $("#"+agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_Nouhinbi).val();
		var d = new Date(xdate);
		var w = ["日","月","火","水","木","金","土"];
		xNouhinbi_W = w[d.getDay()]
		$("#idTNF070_ShokuzaiSearch_NouhinbiLbl").text( xdate + " (" + xNouhinbi_W + ")");
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		
		afInitializeShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN();
		cfOpenPopup<% = xSecond %>("idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (afValidateShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN()) {
			afExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN").get()[0].reset();
		asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod("<%=G_CON_SHITEI_METHOD_VALUE %>");
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".ShiiresakiHacchuShokuzaiSearchAreaOpener<% = xSecond %>_TN", xFuncShowLayer);
		$(document).on("click", "#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnSearch", xFuncSearch);
		$(document).on("click", "#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnClear", xFuncClear);
	} else {
		if ($(".ShiiresakiHacchuShokuzaiSearchAreaOpener<% = xSecond %>_TN").live) {
			$(document).on("click", ".ShiiresakiHacchuShokuzaiSearchAreaOpener<% = xSecond %>_TN" , xFuncShowLayer);
		}
		if ($("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnSearch").live) {
			$(document).on("click", "#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnSearch" , xFuncSearch);
		}
		if ($("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnClear").live) {
			$(document).on("click", "#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnClear" , xFuncClear);
		}
	}
})
<%
'************************************************************************
'*  JS関数名    : asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*              : jrdoVal   :ラジオボタンの値
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(jrdoVal) {    
    var xTempTextName;
		
	switch (jrdoVal) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCode" ).prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTextArea").hide();
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeText").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCode" ).prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeText").hide();
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTextArea").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCode" ).prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTextArea").hide();
		$("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeText").show();
		break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : afInitializeShiiresakiHacchuShokuzaiSearchArea_TN
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afInitializeShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN() {
	$("#frmShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN").get()[0].reset();
	$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_MeisaiWrapper").html("");
	asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod("<%=G_CON_SHITEI_METHOD_VALUE%>");
}
<%'
'************************************************************************
'*  JS関数名    : afValidateShiiresakiHacchuShokuzaiSearch_TN
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afValidateShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN() {
	var $xObj;
	var $xObj2;
	var xMethod;
	
	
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
'*  JS関数名    : afExecuteShiiresakiHacchuShokuzaiSearch_TN
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DispMaxCnt           = $("#idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_selDispMaxCnt").val();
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
		
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_WorkCreateDate       = $("#" + agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_WorkCreateDate).val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_NouhinsakiKigyo = $("#" + agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_NouhinsakiKigyo).val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_HacchusakiShiiresaki = $("#" + agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_HacchusakiShiiresaki).val();
		agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Nouhinbi = $("#" + agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_Nouhinbi).val();
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_MeisaiWrapper").load
		(  "../../tn/tnf070/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch_ajax.asp"
		  , { strTextFieldId			: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Id_TextField
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, strWorkCreateDate         : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_WorkCreateDate
			, strKitenDay               : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_Nouhinbi
			, intDispMaxCnt				: agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_DispMaxCnt
			, lngNouhinsakiKigyo		    : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_NouhinsakiKigyo
			, lngHacchusakiShiiresaki   : agShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_HacchusakiShiiresaki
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
		  , function(text, status) {afExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_CallBack(text, status);}
		);
}
function afExecuteShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_CallBack(text, status) {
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
'*  JS関数名    : afOnClickLink_ShiiresakiHacchuShokuzaiSearch_TN
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdText : テキスト検索のID
'*              : vCode   : コード値
'*              : vIdx    : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afOnClickLink_ShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN(vIdText, vCode, vIdx) {
	$("#" + vIdText).val(vCode);
	$("#idBtnShokuzaiSelect_" + vIdx).hide();
	$("#idShokuzaiSearchSelectLbl_" + vIdx).show();
	asEditDenpyoMeisai('ShokuzaiSearchAreaOpener_TN');
}

//-->
</script>
<%
End Sub
%>
