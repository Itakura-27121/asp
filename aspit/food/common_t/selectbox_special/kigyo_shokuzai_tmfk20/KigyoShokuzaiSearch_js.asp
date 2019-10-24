<!-- KigyoShokuzaiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoShokuzaiSearch_js.asp
'*  機能概要        : 企業食材検索レイヤー共通Javascript処理
'*  備考            : 以下のASPもINCLUDEしてください
'*                  : ・selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp
'*                  : ・selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp
'*                  : ※二重INCLUDEを避けるためこのasp内ではINCLUDEしません
'*  更新履歴        : Rev 16.4.23   No.15_015 selectbox_param/kigyo_shokuzai/*を元に新規作成 by 八太
'*                  : Rev 16.8.17  呼び出し元での基準日の指定が反映されるよう修正、初期値を指定無しに変更 by 森川
'************************************************************************

Sub csIncludeKigyoShokuzaiSearchHeader_tmfk20_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKigyoShokuzaiSearchHeader_tmfk20_Param()
'*  機能概要    : 企業食材検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        : vblnIsSecond＝Falseならclass"KigyoShokuzaiSearchAreaOpener_Param"でレイヤ表示
'*              : vblnIsSecond＝Trueならclass"KigyoShokuzaiSearchAreaOpenerSecond_Param"でレイヤ表示
'*              : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・class="Id_Label"      : ラベルのID
'*              : ・class="Id_Value"      : value値のID
'*              : ・class="LayerTop"      : レイヤのtopの値（例：100px）
'*              : ・class="LayerLeft"     : レイヤのleftの値（例：100px）
'*              : ・class="Id_Shiiresaki" : 仕入先セレクトボックスのID
'*              : ・class="BaseDate"      : 基準日（省略時は指定無し："9999/99/99"）
'*              : ・class="ExcludeHanseihinHacchuDisabled" : 発注不可半製品を除外する場合1
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'*              : Rev 16.8.17  呼び出し元での基準日の指定が反映されるよう修正、初期値を指定無しに変更 by 森川
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（HTMLのID）
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
	
	Call csIncludeCommon_Param()
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idKigyoShokuzaiSearch" & xSecond & "_Param_intDaiBunruiCd", vblnDebugMode)
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idKigyoShokuzaiSearch" & xSecond & "_Param_intChuBunruiCd", vblnDebugMode)
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Label = "strKigyoShokuzaiLabel";
var agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Value = "strKigyoShokuzaiValue";
var agKigyoShokuzaiSearch<% = xSecond %>_Param_InitLabel = "";
var agKigyoShokuzaiSearch<% = xSecond %>_Param_InitValue = "";
var agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Siire = "strSiiresakiCd";
var agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzai = "strGyoshaShokuzaiCd";
var agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzaiName = "strGyoshaShokuzaiName";
<%'検索用パラメータ'%>
var agKigyoShokuzaiSearch<% = xSecond %>_Param_intDispMaxCnt;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_strShiiresaki;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_intShiiresakiValueType;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_blnExcludeHanseihinHacchuDisabled;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_intDaiBunruiCd;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_intChuBunruiCd;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_strCode;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_strName;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_strKikaku;
var agKigyoShokuzaiSearch<% = xSecond %>_Param_strBaseDate;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'企業検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_Label").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Label = $(this).children(".Id_Label").val();}
		if ($(this).children(".Id_Value").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Value = $(this).children(".Id_Value").val();}
		if ($(this).children(".Init_Label").size()  != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_InitLabel = $(this).children(".Init_Label").val();}
		if ($(this).children(".Init_Value").size()  != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_InitValue = $(this).children(".Init_Value").val();}
		if ($(this).children(".Id_Siire").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Siire = $(this).children(".Id_Siire").val();}
		if ($(this).children(".Id_GyoshaShokuzai").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzai = $(this).children(".Id_GyoshaShokuzai").val();}
		if ($(this).children(".Id_GyoshaShokuzaiName").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzaiName = $(this).children(".Id_GyoshaShokuzaiName").val();}
		if ($(this).children(".LayerTop").size()    != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()   != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		agKigyoShokuzaiSearch<% = xSecond %>_Param_strShiiresaki = "0";
		agKigyoShokuzaiSearch<% = xSecond %>_Param_intShiiresakiValueType = <% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>;

		agKigyoShokuzaiSearch<% = xSecond %>_Param_strBaseDate = "9999/99/99";
		if ($(this).children(".BaseDate").size() != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Param_strBaseDate = $(this).children(".BaseDate").val();}

		var $xId_Shiiresaki = $(this).children(".Id_Shiiresaki");
		if ($xId_Shiiresaki.size()    != 0) {
			var $xShiiresaki = $("#" + $xId_Shiiresaki.val());
			if ($xShiiresaki.size() == 1) {
				if ($xShiiresaki.prop("multiple")) {
					agKigyoShokuzaiSearch<% = xSecond %>_Param_strShiiresaki = $xShiiresaki.val().join();
				} else {
					agKigyoShokuzaiSearch<% = xSecond %>_Param_strShiiresaki = $xShiiresaki.val();
				}
			}
			var $xShiiresaki_ValueType = $("#" + $xId_Shiiresaki.val() & "_ValueType");
			if ($xShiiresaki_ValueType.size() == 1) {
				agKigyoShokuzaiSearch<% = xSecond %>_Param_intShiiresakiValueType = $xShiiresaki_ValueType.val();
			}
		}
		agKigyoShokuzaiSearch<% = xSecond %>_Param_blnExcludeHanseihinHacchuDisabled = "0";
		if ($(this).children(".ExcludeHanseihinHacchuDisabled").size() != 0) {
			agKigyoShokuzaiSearch<% = xSecond %>_Param_blnExcludeHanseihinHacchuDisabled = $(this).children(".ExcludeHanseihinHacchuDisabled").val();
		}
		<% If vblnDebugMode Then %>
		if ($("#" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Label).size() == 0) {
			alert("デバッグモード警告：'" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Label + "'が存在しません");
			return;
		}
		if ($("#" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Value).size() == 0) {
			alert("デバッグモード警告：'" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Value + "'が存在しません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeKigyoShokuzaiSearchArea<% = xSecond %>_Param();
		cfOpenPopup<% = xSecond %>("idKigyoShokuzaiSearchArea<% = xSecond %>_Param", xLayerTop, xLayerLeft);
	};
	<%'指定方法ラジオボタン押下時処理の定義'%>
	var xFuncShiteiMethod = function() {
		switch ($("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod]:checked").val()) {
		case "<%=G_CON_SHITEI_METHOD_VALUE%>":
		case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom").prop("disabled", false).removeClass("txtDisabled").show();
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo").prop("disabled", true).addClass("txtDisabled");
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCode").prop("disabled", true).addClass("txtDisabled").hide();
			break;
		case "<%=G_CON_SHITEI_METHOD_RANGE%>":
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom").prop("disabled", false).removeClass("txtDisabled").show();
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo").prop("disabled", false).removeClass("txtDisabled");
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCode").prop("disabled", true).addClass("txtDisabled").hide();
			break;
		case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom").prop("disabled", true).addClass("txtDisabled").hide();
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo").prop("disabled", true).addClass("txtDisabled");
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCode").prop("disabled", false).removeClass("txtDisabled").show();
			break;
		}
	};
	xFuncShiteiMethod();
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateKigyoShokuzaiSearch<% = xSecond %>_Param()) {
			cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Param(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmKigyoShokuzaiSearch<% = xSecond %>_Param").get()[0].reset();
		$("#idKigyoShokuzaiSearch<% = xSecond %>_Param_intDaiBunruiCd").trigger("change");
		xFuncShiteiMethod();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", "input[name=idKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod]", xFuncShiteiMethod);
		$(document).on("click", ".KigyoShokuzaiSearchAreaOpener<% = xSecond %>_Param", xFuncShowLayer);
		$(document).on("click", "#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_btnSearch", xFuncSearch);
		$(document).on("click", "#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_btnClear", xFuncClear);
	} else {
		if ($("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod]").live) {
			$("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod]").live("click", xFuncShiteiMethod);
		}
		if ($(".KigyoShokuzaiSearchAreaOpener<% = xSecond %>_Param").live) {
			$(".KigyoShokuzaiSearchAreaOpener<% = xSecond %>_Param").live("click", xFuncShowLayer);
		}
		if ($("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_btnSearch").live) {
			$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_btnClear").live) {
			$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_btnClear").live("click", xFuncClear);
		}
	}
	$("#" + agSelect_Common_FormId).bind("reset", function() {
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Label).text(agKigyoShokuzaiSearch<% = xSecond %>_Param_InitLabel);
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Value).val(agKigyoShokuzaiSearch<% = xSecond %>_Param_InitValue);
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzaiName).text("");
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzai).val("");
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Siire).val("");
	});
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeKigyoShokuzaiSearchArea_Param
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'************************************************************************
%>
function cfInitializeKigyoShokuzaiSearchArea<% = xSecond %>_Param() {
	$("#frmKigyoShokuzaiSearch<% = xSecond %>_Param").get()[0].reset();
	$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateKigyoShokuzaiSearch_Param
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'************************************************************************
%>
function cfValidateKigyoShokuzaiSearch<% = xSecond %>_Param() {
    var xMethod = $("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param input[name=idKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod]:checked").val();
    if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>") {
        var $xObj = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCode");
        var $xObj2 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTemp");
        <%'全角から半角へ変更(複数) '%>
        cfConvertToHankaku_jQueryObj($xObj);
        <%'空白削除・配列に分解'%>
        var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
        xArray = _.filter(xArray, function(str) {return (str != "")});
        $xObj.val(xArray.join("\n"));
        for (var xIdx in xArray) {
            var xTempValue = xArray[xIdx].trim();
            if (xTempValue != "") {
                $xObj2.val(xTempValue);
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "食材コード", true)) {
                    $xObj.focus();
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
                    $xObj.focus();
                    return false;
                }
            } else {
                xArray.splice(xIdx, 1);
            }
        }
    } else {
        var $xObj1 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom");
        var $xObj2 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo");
        <%'全角から半角へ変更(From) '%>
        cfConvertToHankaku_jQueryObj($xObj1);
        <%'食材コードチェック(From) '%>
        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj1, "食材コード", true)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            <%'全角から半角へ変更(To) '%>
            cfConvertToHankaku_jQueryObj($xObj2);
            <%'食材コードチェック(To) '%>
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "食材コード", true)) {
                return false;
            }
            <%'大小比較チェック) '%>
            var xValue1 = $xObj1.val();
            var xValue2 = $xObj2.val();
            if (xValue1!="" && xValue2!="") {
                if (xValue1 > xValue2) {
                    alert("範囲指定が誤っています");
                    csFocus($xObj1);
                    return false;
                }
            }
        }
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idKigyoShokuzaiSearch<% = xSecond %>_Param_strName");
    <%'文字数チェック(50byte) '%>
    if (!cfValidateZenkakuLength_ById("idKigyoShokuzaiSearch<% = xSecond %>_Param_strName", 50)) {
        return false;
    }
    <%'規格検索SQLチェック '%>
    cfValidateSQL_ById("idKigyoShokuzaiSearch<% = xSecond %>_Param_strKikaku");
    <%'文字数チェック(20byte) '%>
    if (!cfValidateZenkakuLength_ById("idKigyoShokuzaiSearch<% = xSecond %>_Param_strKikaku", 20)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteKigyoShokuzaiSearch_Param
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'*              : Rev 16.8.17  呼び出し元での基準日の指定が反映されるよう修正 by 森川
'************************************************************************
%>
function cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Param(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param image").attr("disabled", "disabled");
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agKigyoShokuzaiSearch<% = xSecond %>_Param_intDispMaxCnt       = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_intDispMaxCnt").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Param_intDaiBunruiCd      = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_intDaiBunruiCd").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Param_intChuBunruiCd      = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_intChuBunruiCd").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom         = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo           = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Param_strCode             = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strCode").val().replace(/\n/g, ",");
		agKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod = $("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod]:checked").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Param_strName             = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strName").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Param_strKikaku           = $("#idKigyoShokuzaiSearch<% = xSecond %>_Param_strKikaku").val();
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/kigyo_shokuzai_tmfk20/KigyoShokuzaiSearch_ajax.asp"
		  , { strLabelId				: agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Label
			, strValueId				: agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Value
			, strSiireId				: agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_Siire
			, strGyoshaShokuzaiId 		: agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzai
			, strGyoshaShokuzaiNameId   : agKigyoShokuzaiSearch<% = xSecond %>_Param_Id_GyoshaShokuzaiName
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, intDispMaxCnt				: agKigyoShokuzaiSearch<% = xSecond %>_Param_intDispMaxCnt
			, strShiiresaki				: agKigyoShokuzaiSearch<% = xSecond %>_Param_strShiiresaki
			, intShiiresakiValueType	: agKigyoShokuzaiSearch<% = xSecond %>_Param_intShiiresakiValueType
			, blnExcludeHanseihinHacchuDisabled	: agKigyoShokuzaiSearch<% = xSecond %>_Param_blnExcludeHanseihinHacchuDisabled
			, intDaiBunruiCd			: agKigyoShokuzaiSearch<% = xSecond %>_Param_intDaiBunruiCd
			, intChuBunruiCd			: agKigyoShokuzaiSearch<% = xSecond %>_Param_intChuBunruiCd
			, strCodeFrom				: agKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeFrom
			, strCodeTo					: agKigyoShokuzaiSearch<% = xSecond %>_Param_strCodeTo
			, strCode					: agKigyoShokuzaiSearch<% = xSecond %>_Param_strCode
			, intCodeShiteiMethod		: agKigyoShokuzaiSearch<% = xSecond %>_Param_intCodeShiteiMethod
			, strName					: agSelect_Common_Func_EscapeSJIS(agKigyoShokuzaiSearch<% = xSecond %>_Param_strName)
			, strKikaku					: agSelect_Common_Func_EscapeSJIS(agKigyoShokuzaiSearch<% = xSecond %>_Param_strKikaku)
			, strBaseDate				: agKigyoShokuzaiSearch<% = xSecond %>_Param_strBaseDate
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Param_CallBack(text, status);}
		);
}
function cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Param_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param image").removeAttr("disabled");
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Param_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_KigyoShokuzaiSearch_Param
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vLabelId          : ラベルのID
'*              : vValueId          : value値のID（食材名）
'*              : vSiireId          : 仕入先のID（hidden）
'*              : vGyoshaShokuzaiId : 業者食材CDのID（hidden）
'*              : vLabel            : ラベル値
'*              : vValue            : value値（食材名）
'*              : vSiire            : 仕入先の値
'*              : vGyoshaShokuzai   : 業者食材CDの値
'*  備考        : 
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'************************************************************************
%>
function cfOnClickLink_KigyoShokuzaiSearch<% = xSecond %>_Param(vLabelId, vValueId, vSiireId, vGyoshaShokuzaiId, vGyoshaShokuzaiNameId, vLabel, vValue, vSiire, vGyoshaShokuzai, vGyoshaShokuzaiName, vgKigyoShokuzaiExistFlag) {
    $("#" + vLabelId).text(vLabel);
    $("#" + vSiireId).val(vSiire);
    $("#" + vGyoshaShokuzaiId).val(vGyoshaShokuzai);
    if (vgKigyoShokuzaiExistFlag - 0 == 1 ){
        <% 'M_企業食材がある場合' %>
        $("#" + vGyoshaShokuzaiNameId).text("");
    }
    else {
        <% 'M_企業食材がない場合' %>
        $("#" + vGyoshaShokuzaiNameId).text("　　【業者食材情報】" + vGyoshaShokuzaiName);
    }

    if (vValue != "（未設定）" ){
        $("#" + vValueId).val(vValue);
    }
    else{
        <%'企業食材CDは未設定なら渡さない'%>
        $("#" + vValueId).val("");
    }
        
    cfClosePopup<% = xSecond %>();
}

//-->
</script>
<%
End Sub
%>
