<!-- FurikaeMokutekiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名    : FurikaeMokutekiSearch_js.asp
'*  機能概要        : 振替目的検索レイヤーJavascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.11.19 新規作成 by 成尾
'*              　　: Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************

Sub asIncludeFurikaeMokutekiSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeFurikaeMokutekiSearchHeader_Param()
'*  機能概要    : 振替目的検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*          　　: Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
'■変数（HTMLのID）
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'呼出元情報%>
var agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox   = "idFurikaeMokutekiSelector";
var agFurikaeMokutekiSearch<% = xSecond %>_Id_KigyoSelect = "idKigyoSelector";

<%'検索用パラメータ%>
var agFurikaeMokutekiSearch<% = xSecond %>_DispMaxCnt;
var agFurikaeMokutekiSearch<% = xSecond %>_ValueType = "<% = P_CON_FURIKAEMOKUTEKI_SEARCH_VALUE_TYPE_CODE %>";	<%' セレクトボックスの値の持ち方 %>
var agFurikaeMokutekiSearch<% = xSecond %>_DataType;
var agFurikaeMokutekiSearch<% = xSecond %>_CodeFrom;
var agFurikaeMokutekiSearch<% = xSecond %>_CodeTo;
var agFurikaeMokutekiSearch<% = xSecond %>_Name;
var agFurikaeMokutekiSearch<% = xSecond %>_SelKigyoCd = "0";
var agFurikaeMokutekiSearch<% = xSecond %>_HaisouFurikaeTenpoFlg = "0";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	cfInitialze_Select_Common();
	<%'振替目的検索ボタン押下時処理・変数取得・振替目的検索レイヤーを表示%>
	$(".FurikaeMokutekiSearchAreaOpener<% = xSecond %>").live("click", function() {
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 %>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 %>
		if ($(this).children(".Id_SelectBox").size()   != 0) {agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox   = $(this).children(".Id_SelectBox").val();}
		if ($(this).children(".Id_KigyoSelect").size() != 0) {agFurikaeMokutekiSearch<% = xSecond %>_Id_KigyoSelect = $(this).children(".Id_KigyoSelect").val();}
		if ($(this).children(".LayerTop").size()       != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
		if ($(this).children(".LayerLeft").size()      != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
		if ($("#" + agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").size() != 0) {
			agFurikaeMokutekiSearch<% = xSecond %>_ValueType = $("#" + agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox + "_ValueType").val();
		}
		<% If vblnDebugMode Then %>
		if (!cfIsSelectBox(agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox)) {
			alert("デバッグモード警告：'" + agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox + "'がセレクトボックスでありません");
			return;
		}
		<% End If %>
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		afInitializeFurikaeMokutekiSearchArea<% = xSecond %>();

		cfOpenPopup<% = xSecond %>("idFurikaeMokutekiSearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	});
	<%' 検索ボタン・クリアボタンの処理定義 %>
	$("#idFurikaeMokutekiSearchArea<% = xSecond %>_btnSearch").live("click", function() {
		if (afValidateFurikaeMokutekiSearch<% = xSecond %>()) {
			afExecuteFurikaeMokutekiSearch<% = xSecond %>(0, 0);
		}
	});
	$("#idFurikaeMokutekiSearchArea<% = xSecond %>_btnClear").live("click", function() {
		$("#idFurikaeMokutekiSearch<% = xSecond %>_txtName").val("");
		$("#idFurikaeMokutekiSearch<% = xSecond %>_txtCodeFrom").val("");
		$("#idFurikaeMokutekiSearch<% = xSecond %>_txtCodeTo").val("");
	});
})
<%
'************************************************************************
'*  JS関数名    : afInitializeFurikaeMokutekiSearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afInitializeFurikaeMokutekiSearchArea<% = xSecond %>() {
	//$("#frmFurikaeMokutekiSearch<% = xSecond %>").get()[0].reset();
	$("#idFurikaeMokutekiSearchArea<% = xSecond %>_MeisaiWrapper").html("");
}
<%
'************************************************************************
'*  JS関数名    : afValidateFurikaeMokutekiSearch
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afValidateFurikaeMokutekiSearch<% = xSecond %>() {
	<%'全角から半角へ変更(From) %>
	cfConvertToHankaku_ById("idFurikaeMokutekiSearch<% = xSecond %>_txtCodeFrom");
	<%'数値チェック(From) %>
	if (!cfValidateIsCode_ById("idFurikaeMokutekiSearch<% = xSecond %>_txtCodeFrom", 1)) {
		return false;
	}
	<%'全角から半角へ変更(To) %>
	cfConvertToHankaku_ById("idFurikaeMokutekiSearch<% = xSecond %>_txtCodeTo");
	<%'数値チェック(To) %>
	if (!cfValidateIsCode_ById("idFurikaeMokutekiSearch<% = xSecond %>_txtCodeTo", 1)) {
		return false;
	}
	<%'大小比較チェック) %>
	if (!cfValidateNumCompare_ById("idFurikaeMokutekiSearch<% = xSecond %>_txtCodeFrom", "idFurikaeMokutekiSearch<% = xSecond %>_txtCodeTo")) {
		return false;
	}
	<%'名称検索SQLチェック %>
	cfValidateSQL_ById("idFurikaeMokutekiSearch<% = xSecond %>_txtName");
	<%'文字数チェック(30byte) %>
	if (!cfValidateZenkakuLength_ById("idFurikaeMokutekiSearch<% = xSecond %>_txtName", 30)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afExecuteFurikaeMokutekiSearch
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
%>
function afExecuteFurikaeMokutekiSearch<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする %>
	$("#idFurikaeMokutekiSearchArea<% = xSecond %> image").attr("disabled", "disabled");
	<%' 検索用値を取得(初回検索時のみ) %>
	if (vPageHoukou == 0) {
		agFurikaeMokutekiSearch<% = xSecond %>_DispMaxCnt               = $("#idFurikaeMokutekiSearch<% = xSecond %>_selDispMaxCnt").val();
		agFurikaeMokutekiSearch<% = xSecond %>_DataType                 = $("input[name='rdoFurikaeMokutekiSearch<% = xSecond %>_DataType']:checked").val();
		agFurikaeMokutekiSearch<% = xSecond %>_CodeFrom                 = $("#idFurikaeMokutekiSearch<% = xSecond %>_txtCodeFrom").val();
		agFurikaeMokutekiSearch<% = xSecond %>_CodeTo                   = $("#idFurikaeMokutekiSearch<% = xSecond %>_txtCodeTo").val();
		agFurikaeMokutekiSearch<% = xSecond %>_Name                     = $("#idFurikaeMokutekiSearch<% = xSecond %>_txtName").val();
		agFurikaeMokutekiSearch<% = xSecond %>_HaisouFurikaeTenpoFlg    = $("#idFurikaeMokutekiSearch<% = xSecond %>_HaisouFurikaeTenpoFlg").val();
		<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） %>
		if (agFurikaeMokutekiSearch<% = xSecond %>_Id_KigyoSelect != "" && cfIsSingleSelectBox(agFurikaeMokutekiSearch<% = xSecond %>_Id_KigyoSelect)) {
			agFurikaeMokutekiSearch<% = xSecond %>_SelKigyoCd = $("#" + agFurikaeMokutekiSearch<% = xSecond %>_Id_KigyoSelect).val();
		}
	}
	<%' 待ち画像表示 %>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 %>
	csAspitLoad({
	    selector   : "#idFurikaeMokutekiSearchArea<% = xSecond %>_MeisaiWrapper"
        ,name       : "afExecuteFurikaeMokutekiSearch<% = xSecond %>"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/furikaeMokuteki/FurikaeMokutekiSearch_ajax.asp"
        ,data       : {   strSelectId               : agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox
			            , intMode                   : agSelect_Common_Mode
			            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
			            , strLogonUserId            : agSelect_Common_LogonUserId
			            , intTenpoKubun             : agSelect_Common_TenpoKubun
			            , strKitenDay               : agSelect_Common_KitenDay
			            , lngSelKigyoCd             : agFurikaeMokutekiSearch<% = xSecond %>_SelKigyoCd
			            , intDispMaxCnt             : agFurikaeMokutekiSearch<% = xSecond %>_DispMaxCnt
			            , intValueType              : agFurikaeMokutekiSearch<% = xSecond %>_ValueType
			            , intDataType               : agFurikaeMokutekiSearch<% = xSecond %>_DataType
			            , strCodeFrom               : agFurikaeMokutekiSearch<% = xSecond %>_CodeFrom
			            , strCodeTo                 : agFurikaeMokutekiSearch<% = xSecond %>_CodeTo
			            , strName                   : agSelect_Common_Func_EscapeSJIS(agFurikaeMokutekiSearch<% = xSecond %>_Name)
			            , intPageHoukou             : vPageHoukou
			            , lngRcdNumber              : vRcdNumber
			            , blnMultipleFlg            : $("#" + agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox).attr("multiple")
			            , strSelectedVal            : $("#" + agFurikaeMokutekiSearch<% = xSecond %>_Id_SelectBox).val() + ""
			            , strSecond                 : "<% = xSecond %>"
                        , intHaisouFurikaeTenpoFlg  : agFurikaeMokutekiSearch<% = xSecond %>_HaisouFurikaeTenpoFlg
			            , blnDebugMode              : "<% = vblnDebugMode %>"
        }
        ,success    : function(text) { // 正常系処理
            <%' コマンドボタンの使用不可解除 %>
            $("#idFurikaeMokutekiSearchArea<% = xSecond %> image").removeAttr("disabled");
            <%' 画面サイズを設定 %>
            csSetPopupSize();
        }
        ,error    : function(text) { // 通信タイムアウト時処理
            <%' ajaxエラー %>
            <% If vblnDebugMode Then %>
            $("#idFurikaeMokutekiSearchArea<% = xSecond %>_MeisaiWrapper").html(text);
            <% End If %>
        }
        ,complete   : function(text) { // 共通後処理
            <%' 待ち画像非表示 %>
            agSelect_Common_Func_AjaxWaitHide();
        }
	});


}

<%
'************************************************************************
'*  JS関数名    : afOnClickLink_FurikaeMokutekiSearch
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vIdSelect : セレクトのID
'*              : vValue    : セレクト用の値
'*  備考        : 振替目的がシングルセレクトの場合
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afOnClickLink_FurikaeMokutekiSearch<% = xSecond %>(vIdSelect, vValue) {

	$("#" + vIdSelect).val(vValue);
	$("#" + vIdSelect).trigger("change");
	cfClosePopup<% = xSecond %>();
}


//-->
</script>
<%
End Sub
%>
