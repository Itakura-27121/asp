<!-- Rev 23.4.26 S_KigyoSearch_js.asp -->
<%
'************************************************************************
'*  ファイル名   : S_KigyoSearch_js.asp
'*  機能概要     : 企業セレクト共通Javascript処理
'*  備考         :
'*  更新履歴     : Rev 11.11.16 新規作成 by 神田
'*  更新履歴　   : Rev 11.11.29 複数選択対応 by 田坂
'*               : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*               : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
Sub csIncludeSKigyoSearchHeader()
'************************************************************************
'*  関数名　　: Sub csIncludeSKigyoSearchHeader()
'*  機能概要　: 企業検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.16 新規作成 by 神田
'*  更新履歴　: Rev 11.11.29 複数選択対応 by 田坂
'*            : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*            : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/s_kigyo/S_KigyoSearch.js"></script>
<script type="text/javascript">
<!--

var agSKigyoSelect_Mode          = "0";	// モード(0:M_企業仕入先から取得)
var agSKigyoSearch_LogonShiireCd = "";	// ﾛｸﾞｵﾝ仕入先CD
var agSKigyoSelect_LogonEigyoCd  = "";	// ﾛｸﾞｵﾝ営業所CD
var agSKigyoSelect_LogonUserId   = "";	// ﾛｸﾞｵﾝﾕｰｻﾞID
var agSKigyoSearch_LayerTop      = "";	// 店舗検索レイヤーのTOP位置
var agSKigyoSearch_LayerLeft     = "";	// 店舗検索レイヤーのLEFT位置

var agSKigyoSearch_ExistsEigyosho = false;	// 連動元営業所セレクト有無

var agSKigyoSearch_DispMaxCnt;
var agSKigyoSearch_CodeFrom;
var agSKigyoSearch_CodeTo;
var agSKigyoSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".SKigyoSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()          != 0) {agSKigyoSelect_Mode          = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonShiireCd").size() != 0) {agSKigyoSearch_LogonShiireCd = $("#idSelect_Common_LogonShiireCd").val();}
		if ($("#idSelect_Common_LogonEigyoCd").size()  != 0) {agSKigyoSelect_LogonEigyoCd  = $("#idSelect_Common_LogonEigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()   != 0) {agSKigyoSelect_LogonUserId   = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSearch_SKigyo_LayerTop").size()      != 0) {agSKigyoSearch_LayerTop      = $("#idSearch_SKigyo_LayerTop").val();}
		if ($("#idSearch_SKigyo_LayerLeft").size()     != 0) {agSKigyoSearch_LayerLeft     = $("#idSearch_SKigyo_LayerLeft").val();}
    }
    
    //連動元営業所セレクト有無
    agSKigyoSearch_ExistsEigyosho = cfIsSingleSelectBox("idEigyoshoSelector");
    
    // 企業検索ボタン押下時処理
    $(".SKigyoSearchAreaOpener").click(function(){
		cfInitializeSKigyoSearchArea();
		// 企業検索レイヤーを表示
		if ((agSKigyoSearch_LayerTop != "") && (agSKigyoSearch_LayerLeft != "")) {
			cfOpenPopup("idSKigyoSearchArea", agSKigyoSearch_LayerTop, agSKigyoSearch_LayerLeft);
		} else if (agSKigyoSearch_LayerTop != "") {
			cfOpenPopup("idSKigyoSearchArea", agSKigyoSearch_LayerTop);
		} else if (agSKigyoSearch_LayerLeft != "") {
			cfOpenPopup("idSKigyoSearchArea", undefined, agSKigyoSearch_LayerLeft);
		} else {
			cfOpenPopup("idSKigyoSearchArea");
		}
    })
	
})

// 企業検索画面の初期化
function cfInitializeSKigyoSearchArea() {
	document.frmSKigyoListSearch.reset();
	$("#idSKigyoSearchArea_MeisaiWrapper").html("");
}

// 企業検索処理
function cfExecuteSKigyoSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idSKigyoSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agSKigyoSearch_DispMaxCnt = document.frmSKigyoListSearch.selDispNum.value;
		agSKigyoSearch_CodeFrom   = document.frmSKigyoListSearch.txtCodeFrom.value;
		agSKigyoSearch_CodeTo     = document.frmSKigyoListSearch.txtCodeTo.value;
		agSKigyoSearch_Name       = document.frmSKigyoListSearch.txtName.value;
	}
    // 選択営業所CD取得
    var xEigyoshoCode = agSKigyoSelect_LogonEigyoCd;
    if (agSKigyoSearch_ExistsEigyosho) {
        xEigyoshoCode = $("#idEigyoshoSelector").val();
    }
	// 待ち画像表示
    $("#idAjaxWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idSKigyoSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/s_kigyo/S_KigyoSearch_ajax.asp"
		 , {  Mode          : agSKigyoSelect_Mode
		    , LogonShiireCd	: agSKigyoSearch_LogonShiireCd
		    , LogonEigyoCd  : xEigyoshoCode
		    , CodeFrom      : agSKigyoSearch_CodeFrom
		    , CodeTo        : agSKigyoSearch_CodeTo
		    , Name          : cfSKigyoSearch_EscapeSJIS(agSKigyoSearch_Name)
		    , DispMaxCnt    : agSKigyoSearch_DispMaxCnt
		    , KensakuHoukou	: xHoukou
		    , StartNum      : xStartNum
		    , FlagMultiple	: $("#idSKigyoSelector").attr("multiple")
		    , SelectedVal   : $("#idSKigyoSelector").val() + ""
			, LogonUserId   : agSKigyoSelect_LogonUserId
		   }
         , function(text, status) {cfExecuteSKigyoSearch_CallBack(text, status);}
        );
}
// 企業検索処理(コールバック)
function cfExecuteSKigyoSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idSKigyoSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}



// 企業選択時処理
function cfOnClickSelectedSKigyoLink(xIndex) {
	$("#idSKigyoSelector").val(xIndex);
	$("#idSKigyoSelector").trigger("change");
	cfClosePopup();
}

// 企業複数選択のチェックボックス押下時処理
function cfOnChangeSKigyoMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idSKigyoSelectoeOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idSKigyoSelectoeOption_0").removeAttr("selected");
	} else {
		$("#idSKigyoSelectoeOption_" + xObj.value).removeAttr("selected");
		// 選択店舗が存在しない場合は"選択無し"を選択する
		if ($("#idSKigyoSelector").val() == null) {
			$("#idSKigyoSelectoeOption_0").attr("selected", "selected");
		}
	}
    $("#idSKigyoSelector").trigger("change");
}

// 企業複数選択のチェックボックスボタンを全選択する
function cfSKigyoMultiSelectCheckBox_AllCheck() {
	$("#idSKigyoSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idSKigyoSearchArea_MeisaiTable input:checkbox").each(function(){
        $("#idSKigyoSelectoeOption_" + $(this)[0].value).attr("selected", "selected");
	});
	// "選択無し"の選択を外す
	$("#idSKigyoSelectoeOption_0").removeAttr("selected");
    $("#idSKigyoSelector").trigger("change");
}

// 企業複数選択のチェックボックスボタンを全選択解除する
function cfSKigyoMultiSelectCheckBox_AllCheckOff() {
	$("#idSKigyoSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idSKigyoSearchArea_MeisaiTable input:checkbox").each(function(){
        $("#idSKigyoSelectoeOption_" + $(this)[0].value).removeAttr("selected");
	});
    $("#idSKigyoSelectoeOption_0").attr("selected", "selected");
    $("#idSKigyoSelector").trigger("change");
}

function cfSKigyoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmSKigyoListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmSKigyoListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmSKigyoListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmSKigyoListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmSKigyoListSearch.txtCodeFrom","document.frmSKigyoListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmSKigyoListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
