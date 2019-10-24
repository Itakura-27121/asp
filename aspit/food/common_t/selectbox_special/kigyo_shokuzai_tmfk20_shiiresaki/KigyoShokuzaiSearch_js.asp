<!-- KigyoShokuzaiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoShokuzaiSearch_js.asp
'*  機能概要        : 企業食材検索レイヤー(仕入先ログイン用)共通Javascript処理
'*  備考            : 以下のASPもINCLUDEしてください
'*                  : ・selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp
'*                  : ・selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp
'*                  : ※二重INCLUDEを避けるためこのasp内ではINCLUDEしません
'*  更新履歴        : Rev 16.4.23   No.15_015 selectbox_shiiresaki/kigyo_shokuzai/*を元に新規作成 by 八太
'*                  : Rev 16.8.17  呼び出し元での基準日の指定が反映されるよう修正、初期値を指定無しに変更 by 森川
'*                  : Rev 19.1.8   No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

Sub csIncludeKigyoShokuzaiSearchHeader_tmfk20_Shiiresaki(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKigyoShokuzaiSearchHeader_tmfk20_Shiiresaki()
'*  機能概要    : 企業食材検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        : vblnIsSecond＝Falseならclass"KigyoShokuzaiSearchAreaOpener_Shiiresaki"でレイヤ表示
'*              : vblnIsSecond＝Trueならclass"KigyoShokuzaiSearchAreaOpenerSecond_Shiiresaki"でレイヤ表示
'*              : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・class="Id_Label"      : ラベルのID
'*              : ・class="Id_Value"      : value値のID
'*              : ・class="LayerTop"      : レイヤのtopの値（例：100px）
'*              : ・class="LayerLeft"     : レイヤのleftの値（例：100px）
'*              : ・class="Id_Kigyo"      : 企業セレクトボックスのID
'*              : ・class="BaseDate"      : 基準日（省略時は指定無し："9999/99/99"）
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'*              : Rev 16.8.17  呼び出し元での基準日の指定が反映されるよう修正、初期値を指定無しに変更 by 森川
'*              : Rev 19.1.8   No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（HTMLのID）
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
	
	Call csIncludeCommon_Param()
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idKigyoShokuzaiSearch" & xSecond & "_Shiiresaki_intDaiBunruiCd", vblnDebugMode)
	Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idKigyoShokuzaiSearch" & xSecond & "_Shiiresaki_intChuBunruiCd", vblnDebugMode)
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Label = "idKigyoShokuzaiLabel";
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Value = "idKigyoShokuzaiValue";
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_InitLabel = "";
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_InitValue = "";
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Siire = "strSiiresakiCd";
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzai = "strGyoshaShokuzaiCd";
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzaiName = "strGyoshaShokuzaiName";
<%'検索用パラメータ'%>
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDispMaxCnt;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKigyo;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intKigyoValueType = <% = G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE %>;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strName;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKikaku;
var agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strBaseDate;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'企業検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_Label").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Label = $(this).children(".Id_Label").val();}
		if ($(this).children(".Id_Value").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Value = $(this).children(".Id_Value").val();}
		if ($(this).children(".Init_Label").size()  != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_InitLabel = $(this).children(".Init_Label").val();}
		if ($(this).children(".Init_Value").size()  != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_InitValue = $(this).children(".Init_Value").val();}
		if ($(this).children(".Id_Siire").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Siire = $(this).children(".Id_Siire").val();}
		if ($(this).children(".Id_GyoshaShokuzai").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzai = $(this).children(".Id_GyoshaShokuzai").val();}
		if ($(this).children(".Id_GyoshaShokuzaiName").size()    != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzaiName = $(this).children(".Id_GyoshaShokuzaiName").val();}
		if ($(this).children(".LayerTop").size()    != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()   != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKigyo = "0";
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intKigyoValueType = <% = G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE %>;

		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strBaseDate = "9999/99/99";
		if ($(this).children(".BaseDate").size() != 0) {agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strBaseDate = $(this).children(".BaseDate").val();}

		var $xId_Kigyo = $(this).children(".Id_Kigyo");
		if ($xId_Kigyo.size() != 0) {
			var xId_Kigyo = $xId_Kigyo.val();
			var $xKigyo = $("#" + xId_Kigyo);
			if ($xKigyo.size() == 1) {
				if ($xKigyo.prop("multiple")) {
					agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKigyo = $xKigyo.val().join();
				} else {
					agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKigyo = $xKigyo.val();
				}
				$xKigyo.change(function(){
					$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Label).text("");
					$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Value).val("");
					$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzaiName).text("");
					$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzai).val("");
					$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Siire).val("");
				});
			}
			var $xKigyo_ValueType = $("#" + xId_Kigyo + "_ValueType");
			if ($xKigyo_ValueType.size() == 1) {
				agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intKigyoValueType = $xKigyo_ValueType.val();
			}
			<%'大分類・中分類と企業セレクトの紐付'%>
			ag_idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd_IdKigyoSelect = xId_Kigyo;
			ag_idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd_IdKigyoSelect = xId_Kigyo;
			cfLoadSelect_idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd();
		}
		<% If vblnDebugMode Then %>
		if ($("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Label).size() == 0) {
			alert("デバッグモード警告：'" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Label + "'が存在しません");
			return;
		}
		if ($("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Value).size() == 0) {
			alert("デバッグモード警告：'" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Value + "'が存在しません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki();
		cfOpenPopup<% = xSecond %>("idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki", xLayerTop, xLayerLeft);
	};
	<%'指定方法ラジオボタン押下時処理の定義'%>
	var xFuncShiteiMethod = function() {
		switch ($("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod]:checked").val()) {
		case "<%=G_CON_SHITEI_METHOD_VALUE%>":
		case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom").prop("disabled", false).removeClass("txtDisabled").show();
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo").prop("disabled", true).addClass("txtDisabled");
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode").prop("disabled", true).addClass("txtDisabled").hide();
			break;
		case "<%=G_CON_SHITEI_METHOD_RANGE%>":
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom").prop("disabled", false).removeClass("txtDisabled").show();
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo").prop("disabled", false).removeClass("txtDisabled");
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode").prop("disabled", true).addClass("txtDisabled").hide();
			break;
		case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom").prop("disabled", true).addClass("txtDisabled").hide();
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo").prop("disabled", true).addClass("txtDisabled");
			$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode").prop("disabled", false).removeClass("txtDisabled").show();
			break;
		}
	};
	xFuncShiteiMethod();
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki()) {
			cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
		$("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd").trigger("change");
		xFuncShiteiMethod();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", "input[name=idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod]", xFuncShiteiMethod);
		$(document).on("click", ".KigyoShokuzaiSearchAreaOpener<% = xSecond %>_Shiiresaki", xFuncShowLayer);
		$(document).on("click", "#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnSearch", xFuncSearch);
		$(document).on("click", "#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnClear", xFuncClear);
	} else {
		if ($("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod]").live) {
			$("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod]").live("click", xFuncShiteiMethod);
		}
		if ($(".KigyoShokuzaiSearchAreaOpener<% = xSecond %>_Shiiresaki").live) {
			$(".KigyoShokuzaiSearchAreaOpener<% = xSecond %>_Shiiresaki").live("click", xFuncShowLayer);
		}
		if ($("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live) {
			$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnClear").live) {
			$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnClear").live("click", xFuncClear);
		}
	}
	$("#" + agSelect_Common_FormId).bind("reset", function() {
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Label).text(agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_InitLabel);
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Value).val(agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_InitValue);
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzaiName).text("");
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzai).val("");
		$("#" + agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Siire).val("");
	});
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeKigyoShokuzaiSearchArea_Shiiresaki
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'************************************************************************
%>
function cfInitializeKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki() {
	$("#frmKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki").get()[0].reset();
	$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateKigyoShokuzaiSearch_Shiiresaki
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'************************************************************************
%>
function cfValidateKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki() {
    var xMethod = $("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki input[name=idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod]:checked").val();
    if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>") {
        var $xObj = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode");
        var $xObj2 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTemp");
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
        var $xObj1 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom");
        var $xObj2 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo");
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
    cfValidateSQL_ById("idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strName");
    <%'文字数チェック(50byte) '%>
    if (!cfValidateZenkakuLength_ById("idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strName", 50)) {
        return false;
    }
    <%'規格検索SQLチェック '%>
    cfValidateSQL_ById("idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKikaku");
    <%'文字数チェック(20byte) '%>
    if (!cfValidateZenkakuLength_ById("idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKikaku", 20)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteKigyoShokuzaiSearch_Shiiresaki
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 16.4.23   No.15_015 新規作成 by 八太
'*              : Rev 16.8.17  呼び出し元での基準日の指定が反映されるよう修正 by 森川
'*              : Rev 19.1.8   No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki image").attr("disabled", "disabled");
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDispMaxCnt           = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDispMaxCnt").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd          = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd          = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget = $("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget]:checked").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom             = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo               = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode                 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode").val().replace(/\n/g, ",");
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod     = $("input[name=idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod]:checked").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strName                 = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strName").val();
		agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKikaku               = $("#idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKikaku").val();
	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/kigyo_shokuzai_tmfk20_shiiresaki/KigyoShokuzaiSearch_ajax.asp"
		  , { strLabelId				: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Label
			, strValueId				: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Value
			, strSiireId				: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_Siire
			, strGyoshaShokuzaiId 		: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzai
			, strGyoshaShokuzaiNameId   : agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_Id_GyoshaShokuzaiName
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intDispMaxCnt				: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDispMaxCnt
			, strKigyo					: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKigyo
			, intKigyoValueType			: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intKigyoValueType
			, intDaiBunruiCd			: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd
			, intChuBunruiCd			: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd
            , intShokuzaiSearchTarget	: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget
			, strCodeFrom				: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom
			, strCodeTo					: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo
			, strCode					: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode
			, intCodeShiteiMethod		: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod
			, strName					: agSelect_Common_Func_EscapeSJIS(agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strName)
			, strKikaku					: agSelect_Common_Func_EscapeSJIS(agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKikaku)
			, strBaseDate				: agKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strBaseDate
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_CallBack(text, status);}
		);
}
function cfExecuteKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki image").removeAttr("disabled");
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_KigyoShokuzaiSearch_Shiiresaki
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
function cfOnClickLink_KigyoShokuzaiSearch<% = xSecond %>_Shiiresaki(vLabelId, vValueId, vSiireId, vGyoshaShokuzaiId, vGyoshaShokuzaiNameId, vLabel, vValue, vSiire, vGyoshaShokuzai, vGyoshaShokuzaiName, vgKigyoShokuzaiExistFlag) {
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
