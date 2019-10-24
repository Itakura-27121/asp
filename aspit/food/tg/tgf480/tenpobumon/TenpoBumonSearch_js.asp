<!-- TenpoBumonSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoBumonSearch_js.asp
'*  機能概要        : 店舗検索レイヤー共通Javascript処理【在庫照会機能専用】
'*  備考            : 
'*  更新履歴		: Rev 15.2.19   新規作成 by 末永
'*                  : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

Sub asIncludeTenpoBumonSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeTenpoBumonSearchHeader_Param()
'*  機能概要    : 店舗検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 15.2.19   新規作成 by 末永
'************************************************************************
'■変数（HTMLのID）
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agTenpoSearch<% = xSecond %>_Id_SelectBox    = "idTenpoBumonSelector";
var agTenpoSearch<% = xSecond %>_Id_KigyoSelect  = "";

<%'検索用パラメータ'%>
var agTenpoSearch<% = xSecond %>_DispMaxCnt;
var agTenpoSearch<% = xSecond %>_TenpoCodeFrom;
var agTenpoSearch<% = xSecond %>_TenpoCodeTo;
var agTenpoSearch<% = xSecond %>_BumonCodeFrom;
var agTenpoSearch<% = xSecond %>_BumonCodeTo;
var agTenpoSearch<% = xSecond %>_TenpoName;
var agTenpoSearch<% = xSecond %>_SelKigyoCd    = "0";


$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'店舗部門検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		if (afChkKijunbi() == false) {
			return false;
		}
		agTenpoSearch<% = xSecond %>_Id_SelectBox    = "idTenpoBumonSelector";
		agTenpoSearch<% = xSecond %>_Id_KigyoSelect  = "";
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		if ($(this).children(".Id_SelectBox").size()    != 0) {agTenpoSearch<% = xSecond %>_Id_SelectBox    = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size()  != 0) {agTenpoSearch<% = xSecond %>_Id_KigyoSelect  = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()        != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()       != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").size() != 0) {
			agTenpoSearch<% = xSecond %>_Id_KigyoSelect = $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_IdKigyoSelect").val();
		}

		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agTenpoSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		afInitializeTenpoBumonSearchArea<% = xSecond %>();
		cfOpenPopup<% = xSecond %>("idTenpoBumonSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
		asToggleDivKensakuTenpoBumonSearch<% = xSecond %>(false);
		afExecuteTenpoBumonSearch<% = xSecond %>(0, 0);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (afValidateTenpoBumonSearch<% = xSecond %>()) {
			afExecuteTenpoBumonSearch<% = xSecond %>(0, 0);
		}
	};
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmTenpoBumonSearch<% = xSecond %>").get()[0].reset();
	};
	<%'開閉ボタン押下時処理の定義'%>
	var xFuncSearchCloser = function() {
		asChangeKensakuDisplayTenpoBumonSearch<% = xSecond %>();
	};	
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".TenpoBumonSearchAreaOpener<% = xSecond %>", xFuncShowLayer);
		$(document).on("click", "#idTenpoBumonSearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idTenpoBumonSearchArea<% = xSecond %>_btnClear", xFuncClear);
		$(document).on("click", ".SearchCloser<% = xSecond %>", xFuncSearchCloser);
	} else {
		if ($(".TenpoBumonSearchAreaOpener<% = xSecond %>").live) {
			$(".TenpoBumonSearchAreaOpener<% = xSecond %>").live("click", xFuncShowLayer);
		}
		if ($("#idTenpoBumonSearchArea<% = xSecond %>_btnSearch").live) {
			$("#idTenpoBumonSearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idTenpoBumonSearchArea<% = xSecond %>_btnClear").live) {
			$("#idTenpoBumonSearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
	}

})

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeKensakuDisplayTenpoBumonSearch<% = xSecond %>() {
    asToggleDivKensakuTenpoBumonSearch<% = xSecond %>($("#divKensaku_TenpoBumonSearch<% = xSecond %>").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asToggleDivKensakuTenpoBumonSearch<% = xSecond %>(vFlg) {
    $("#divKensaku_TenpoBumonSearch<% = xSecond %>").toggle(vFlg);
    <%'画像を変更 '%>
    if (vFlg) {
        $("#idTenpoBumonSearchLayer<% = xSecond %>").attr("title","検索条件入力部の非表示")
                           .attr("alt","検索条件入力部の非表示")
                           .attr("src","<%=G_CON_IMG_BTN_MAXIMIZE%>");
                           
    } else {
        $("#idTenpoBumonSearchLayer<% = xSecond %>").attr("title","検索条件入力部の表示")
                           .attr("alt","検索条件入力部の表示")
                           .attr("src","<%=G_CON_IMG_BTN_MINIMIZE%>");
    }
}

<%'
'************************************************************************
'*  JS関数名    : afInitializeTenpoBumonSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function afInitializeTenpoBumonSearchArea<% = xSecond %>() {
	$("#frmTenpoBumonSearch<% = xSecond %>").get()[0].reset();
	$("#idTenpoBumonSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : afValidateTenpoBumonSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function afValidateTenpoBumonSearch<% = xSecond %>() {
	<%'店舗CD・店舗名称入力チェック' %>
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeFrom");
	<%'数値チェック(From)' %>
	if (!cfValidateIsCode_ById("idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeTo");
	<%'数値チェック(To)' %>
	if (!cfValidateIsCode_ById("idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeFrom", "idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idTenpoBumonSearch<% = xSecond %>_txtTenpoName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idTenpoBumonSearch<% = xSecond %>_txtTenpoName", 30)) {
		return false;
	}
	<%'部門CD・部門名称入力チェック' %>
	<%'全角から半角へ変更(From) '%>
	cfConvertToHankaku_ById("idTenpoBumonSearch<% = xSecond %>_txtBumonCodeFrom");
	<%'数値チェック(From)' %>
	if (!cfValidateIsCode_ById("idTenpoBumonSearch<% = xSecond %>_txtBumonCodeFrom", 0)) {
		return false;
	}
	<%'全角から半角へ変更(To) '%>
	cfConvertToHankaku_ById("idTenpoBumonSearch<% = xSecond %>_txtBumonCodeTo");
	<%'数値チェック(To)' %>
	if (!cfValidateIsCode_ById("idTenpoBumonSearch<% = xSecond %>_txtBumonCodeTo", 0)) {
		return false;
	}
	<%'大小比較チェック) '%>
	if (!cfValidateNumCompare_ById("idTenpoBumonSearch<% = xSecond %>_txtBumonCodeFrom", "idTenpoBumonSearch<% = xSecond %>_txtBumonCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック '%>
	cfValidateSQL_ById("idTenpoBumonSearch<% = xSecond %>_txtBumonName");
	<%'文字数チェック(30byte) '%>
	if (!cfValidateZenkakuLength_ById("idTenpoBumonSearch<% = xSecond %>_txtBumonName", 30)) {
		return false;
	}
	return true;
}
<%'
'************************************************************************
'*  JS関数名    : afChkKijunbi
'*  機能概要    : 基準日チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function afChkKijunbi () {
	<%'基準日：日付チェック' %>
	var $xYear	= $("#dateKijun_Y");
	var $xMonth	= $("#dateKijun_M");
	var $xDay	= $("#dateKijun_D");
	
	if ($xYear.val() == "" || $xMonth.val() == "" || $xDay.val() == "") {
		alert(cfReplaceMessage(MSG_ERR001,"基準日"));
		csFocus($xYear);
		return false;
	}
	if (!cfValidateIsDate_jQueryObj($xYear, $xMonth, $xDay)) {
		return false;
	}
	var xKijunbi = $xYear.val() + "/" + $xMonth.val() + "/" + $xDay.val();
	<%'基準日：在庫管理期間チェック' %>
	if (xKijunbi > $("#hidZaikoKanriKikanTo").val()) {
		alert("基準日が在庫管理期間よりも未来日です。");
		csFocus($xYear);
		return false;
	}

	$("#hidKijunDate").val(xKijunbi);

	<%'基準店舗・部門：選択チェック' %>
	if($("#idTenpoSelector").val() != 0 && $("#idBumonSelector").val() == 0 && $("#idBumonSelector").text() != "　") {
		alert("基準店舗を選択の場合、基準部門を指定してください。");
		csFocus($("#idBumonSelector"));
		return false;
	}

}

<%
'************************************************************************
'*  JS関数名    : afExecuteTenpoBumonSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afExecuteTenpoBumonSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idTenpoBumonSearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agTenpoSearch<% = xSecond %>_DispMaxCnt		= $("#idTenpoBumonSearch<% = xSecond %>_selDispMaxCnt").val();
		agTenpoSearch<% = xSecond %>_TenpoCodeFrom		= $("#idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeFrom").val();
		agTenpoSearch<% = xSecond %>_TenpoCodeTo			= $("#idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeTo").val();
		agTenpoSearch<% = xSecond %>_BumonCodeFrom	= $("#idTenpoBumonSearch<% = xSecond %>_txtBumonCodeFrom").val();
		agTenpoSearch<% = xSecond %>_BumonCodeTo	= $("#idTenpoBumonSearch<% = xSecond %>_txtBumonCodeTo").val();

		agTenpoSearch<% = xSecond %>_TenpoName       = $("#idTenpoBumonSearch<% = xSecond %>_txtTenpoName").val();
		agTenpoSearch<% = xSecond %>_BumonName	= $("#idTenpoBumonSearch<% = xSecond %>_txtBumonName").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
		if (agTenpoSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agTenpoSearch<% = xSecond %>_Id_KigyoSelect)) {
			agTenpoSearch<% = xSecond %>_SelKigyoCd = $("#" + agTenpoSearch<% = xSecond %>_Id_KigyoSelect).val();
		}

	}
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	var xTenpoKubun = $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + "_ThisTenpoKubun").val();
	if (xTenpoKubun == undefined || xTenpoKubun == "") {
		xTenpoKubun = agSelect_Common_TenpoKubun;
	}
	$("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox + " option").each(function(){
		$(this).attr("selected",true);
	});

	csAspitLoad({
	    selector   : "#idTenpoBumonSearchArea<% = xSecond %>_MeisaiWrapper"
        ,name       : "afExecuteTenpoBumonSearch<% = xSecond %>"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../../tg/tgf480/tenpobumon/TenpoBumonSearch_ajax.asp"
        ,data       : { strSelectId				: agTenpoSearch<% = xSecond %>_Id_SelectBox
			            , intMode					: agSelect_Common_Mode
			            , lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			            , strLogonUserId			: agSelect_Common_LogonUserId
			            , intTenpoKubun				: xTenpoKubun
			            , strKitenDay				: $("#hidKijunDate").val()
			            , lngSelKigyoCd				: agTenpoSearch<% = xSecond %>_SelKigyoCd
			            , intDispMaxCnt				: agTenpoSearch<% = xSecond %>_DispMaxCnt
			            , intKijunTenpoCode			: $("#idTenpoSelector").val()
			            , intKijunBumonCode			: $("#idBumonSelector").val()
			            , strTenpoCodeFrom			: agTenpoSearch<% = xSecond %>_TenpoCodeFrom
			            , strTenpoCodeTo			: agTenpoSearch<% = xSecond %>_TenpoCodeTo
			            , strBumonCodeFrom			: agTenpoSearch<% = xSecond %>_BumonCodeFrom
			            , strBumonCodeTo			: agTenpoSearch<% = xSecond %>_BumonCodeTo
			            , strTenpoName				: agSelect_Common_Func_EscapeSJIS(agTenpoSearch<% = xSecond %>_TenpoName)
			            , intPageHoukou				: vPageHoukou
			            , lngRcdNumber				: vRcdNumber
			            , strSelectedVal			: $("#" + agTenpoSearch<% = xSecond %>_Id_SelectBox).val() + ""
			            , strSecond					: "<% = xSecond %>"
			            , blnDebugMode				: "<% = vblnDebugMode %>"
			            , intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
                        }
        ,success    : afExecuteTenpoBumonSearch<% = xSecond %>_CallBack
        ,timeout    : afExecuteTenpoBumonSearch<% = xSecond %>_CallBack
        ,complete   : function(text, status) {
        }
	});
}
function afExecuteTenpoBumonSearch<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idTenpoBumonSearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idTenpoBumonSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : afOnClickLink_TenpoBumonSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vIndex    : INDEX（1～）
'*  備考        : 店舗がシングルセレクトの場合
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function afOnClickLink_TenpoBumonSearch<% = xSecond %>(vIdSelect, vIndex) {
	$("#" + vIdSelect).val(vIndex);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}
<%'
'************************************************************************
'*  JS関数名    : afOnChangeCheckBox_TenpoBumonSearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : vIdSelect		: セレクトのID
'*              : vObj			: チェックボックスのオブジェクト
'*              : vTenpoCd		: 選択店舗CD
'*				: vTenpoName	: 選択店舗名称
'*              : vBumonCd		: 選択部門CD
'*				: vBumonName	: 選択部門名称
'*  備考        : チェックした店舗部門をセレクトに配置する
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function afOnChangeCheckBox_TenpoBumonSearchMultiSelect<% = xSecond %>(vIdSelect, vObj, vTenpoCd, vTenpoName, vBumonCd, vBumonName) {
	if (vObj.checked) {
		if ($("#" + vIdSelect).children().length < 20) {
			if (vBumonName == "") {
				$("#" + vIdSelect).append($('<option>').html(vTenpoName).val(vTenpoCd + vBumonCd ));
			} else {
				$("#" + vIdSelect).append($('<option>').html(vTenpoName + "（" + vBumonName + "）").val(vTenpoCd + vBumonCd ));
			}			
			
		} else {
			alert("表示対象として選択した店舗部門が20件を超えました。\n(選択最大件数:20件)");
			vObj.checked = false;
			return false;
		}
	} else {
		$("#" + vIdSelect + " [value='" + vTenpoCd + vBumonCd + "']").remove();

	}
}
<%
'************************************************************************
'*  JS関数名    : afChangeAllCheckbox_TenpoBumonSearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : vIdSelect : セレクトのID
'*              : vFlg : 全選択の場合true, 全選択解除の場合false
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function afChangeAllCheckbox_TenpoBumonSearchMultiSelect<% = xSecond %>(vIdSelect, vFlg) {
	var xTenpoCd;
	var xBumonCd;
	var xTenpoName;
	var xBumonName;
	if (vFlg) {
		for (var i = 0; i < $("#idCount_" + vIdSelect).val(); i++) {
			xTenpoCd = $("#idTenpoCd_" + vIdSelect + "_" + i).val();
			xBumonCd = $("#idBumonCd_" + vIdSelect + "_" + i).val();
			xTenpoName = $("#idTenpoName_" + vIdSelect + "_" + i).val();
			xBumonName = $("#idBumonName_" + vIdSelect + "_" + i).val();
			$("#idCheck_" + vIdSelect + "_" + i).prop("checked", true);
			if ($("#" + vIdSelect + " [value='" + xTenpoCd + xBumonCd + "']").val() == undefined) {
				if ($("#" + vIdSelect).children().length < 20) {
					if (xBumonName == "") {
						$("#" + vIdSelect).append($('<option>').html( xTenpoName ).val(xTenpoCd+xBumonCd));
					} else {
						$("#" + vIdSelect).append($('<option>').html( xTenpoName + "（" + xBumonName + "）" ).val(xTenpoCd+xBumonCd));
					}
				} else {
					alert("表示対象として選択した店舗部門が20件を超えました。\n(選択最大件数:20件)");
					$("#idCheck_" + vIdSelect + "_" + i).prop("checked", false);
					return false;
				}			
				
			}
		}
	} else {
		for (var i = 0; i < $("#idCount_" + vIdSelect).val(); i++) {
			xTenpoCd = $("#idTenpoCd_" + vIdSelect + "_" + i).val();
			xBumonCd = $("#idBumonCd_" + vIdSelect + "_" + i).val();
			xTenpoName = $("#idTenpoName_" + vIdSelect + "_" + i).val();
			xBumonName = $("#idBumonName_" + vIdSelect + "_" + i).val();
			$("#idCheck_" + vIdSelect + "_" + i).prop("checked", false);
			$("#" + vIdSelect + " [value='" + xTenpoCd + xBumonCd + "']").remove();
		}
	}
}

//-->
</script>
<%
End Sub
%>
