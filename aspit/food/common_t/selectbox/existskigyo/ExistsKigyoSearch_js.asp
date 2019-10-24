<!-- Rev 13.3.196 ExistsKigyoSearch_js.asp -->
<%
'************************************************************************
'*  ファイル名   : ExistsKigyoSearch_js.asp
'*  機能概要     : 企業セレクト共通Javascript処理
'*  備考         :
'*  更新履歴     : Rev 13.3.19 新規作成 by tamura
'************************************************************************
Sub csIncludeExistsKigyoSearchHeader()
'************************************************************************
'*  関数名　　: Sub csIncludeExistsKigyoSearchHeader()
'*  機能概要　: 企業検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/existskigyo/ExistsKigyo.js"></script>
<script type="text/javascript">
<!--

var agExistsKigyoSelect_Mode          = "0";	// モード(0:M_企業仕入先から取得)
var agExistsKigyoSearch_LogonShiireCd = "";	// ﾛｸﾞｵﾝ仕入先CD
var agExistsKigyoSelect_LogonEigyoCd  = "";	// ﾛｸﾞｵﾝ営業所CD
var agExistsKigyoSearch_LayerTop      = "";	// 店舗検索レイヤーのTOP位置
var agExistsKigyoSearch_LayerLeft     = "";	// 店舗検索レイヤーのLEFT位置
var agExistsKigyoSelect_ExistsTable   = "";	// exists条件テーブル

var agExistsKigyoSearch_DispMaxCnt;
var agExistsKigyoSearch_CodeFrom;
var agExistsKigyoSearch_CodeTo;
var agExistsKigyoSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".ExistsKigyoSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()          != 0) {agExistsKigyoSelect_Mode          = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonShiireCd").size() != 0) {agExistsKigyoSearch_LogonShiireCd = $("#idSelect_Common_LogonShiireCd").val();}
		if ($("#idSelect_Common_LogonEigyoCd").size()  != 0) {agExistsKigyoSelect_LogonEigyoCd  = $("#idSelect_Common_LogonEigyoCd").val();}
		if ($("#idSearch_ExistsKigyo_LayerTop").size()      != 0) {agExistsKigyoSearch_LayerTop      = $("#idSearch_ExistsKigyo_LayerTop").val();}
		if ($("#idSearch_ExistsKigyo_LayerLeft").size()     != 0) {agExistsKigyoSearch_LayerLeft     = $("#idSearch_ExistsKigyo_LayerLeft").val();}
		if ($("#idSelect_Common_ExistsTable").size() != 0) {agExistsKigyoSelect_ExistsTable = $("#idSelect_Common_ExistsTable").val();}
    }
    
    // 企業検索ボタン押下時処理
    $(".ExistsKigyoSearchAreaOpener").click(function(){
		cfInitializeExistsKigyoSearchArea();
		// 企業検索レイヤーを表示
		if ((agExistsKigyoSearch_LayerTop != "") && (agExistsKigyoSearch_LayerLeft != "")) {
			cfOpenPopup("idExistsKigyoSearchArea", agExistsKigyoSearch_LayerTop, agExistsKigyoSearch_LayerLeft);
		} else if (agExistsKigyoSearch_LayerTop != "") {
			cfOpenPopup("idExistsKigyoSearchArea", agExistsKigyoSearch_LayerTop);
		} else if (agExistsKigyoSearch_LayerLeft != "") {
			cfOpenPopup("idExistsKigyoSearchArea", undefined, agExistsKigyoSearch_LayerLeft);
		} else {
			cfOpenPopup("idExistsKigyoSearchArea");
		}
    })
	
})

// 企業検索画面の初期化
function cfInitializeExistsKigyoSearchArea() {
	document.frmExistsKigyoListSearch.reset();
	$("#idExistsKigyoSearchArea_MeisaiWrapper").html("");
}

// 企業検索処理
function cfExecuteExistsKigyoSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idExistsKigyoSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agExistsKigyoSearch_DispMaxCnt = document.frmExistsKigyoListSearch.selDispNum.value;
		agExistsKigyoSearch_CodeFrom   = document.frmExistsKigyoListSearch.txtCodeFrom.value;
		agExistsKigyoSearch_CodeTo     = document.frmExistsKigyoListSearch.txtCodeTo.value;
		agExistsKigyoSearch_Name       = document.frmExistsKigyoListSearch.txtName.value;
	}
	//テーブル条件追加
	
	// 待ち画像表示
    $("#idAjaxWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idExistsKigyoSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/ExistsKigyo/ExistsKigyoSearch_ajax.asp"
		 , {  CodeFrom      : agExistsKigyoSearch_CodeFrom
		    , CodeTo        : agExistsKigyoSearch_CodeTo
		    , Name          : cfExistsKigyoSearch_EscapeSJIS(agExistsKigyoSearch_Name)
		    , DispMaxCnt    : agExistsKigyoSearch_DispMaxCnt
		    , KensakuHoukou	: xHoukou
		    , StartNum      : xStartNum
		    , FlagMultiple	: $("#idExistsKigyoSelector").attr("multiple")
		    , SelectedVal   : $("#idExistsKigyoSelector").val() + ""
		    , ExistsTable   : cfExistsKigyoSearch_EscapeSJIS(agExistsKigyoSelect_ExistsTable) + ""
		   }
         , function(text, status) {cfExecuteExistsKigyoSearch_CallBack(text, status);}
        );
}
// 企業検索処理(コールバック)
function cfExecuteExistsKigyoSearch_CallBack(text, status) {
	//alert(text.substring(text.length - 1000));
	//alert(status);
	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idExistsKigyoSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}



// 企業選択時処理
function cfOnClickSelectedExistsKigyoLink(xIndex) {
	$("#idExistsKigyoSelector").val(xIndex);
	$("#idExistsKigyoSelector").trigger("change");
	cfClosePopup();
}

// 企業複数選択のチェックボックス押下時処理
function cfOnChangeExistsKigyoMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idExistsKigyoSelectoeOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idExistsKigyoSelectoeOption_0").removeAttr("selected");
	} else {
		$("#idExistsKigyoSelectoeOption_" + xObj.value).removeAttr("selected");
		// 選択店舗が存在しない場合は"選択無し"を選択する
		if ($("#idExistsKigyoSelector").val() == null) {
			$("#idExistsKigyoSelectoeOption_0").attr("selected", "selected");
		}
	}
    $("#idExistsKigyoSelector").trigger("change");
}

// 企業複数選択のチェックボックスボタンを全選択する
function cfExistsKigyoMultiSelectCheckBox_AllCheck() {
	$("#idExistsKigyoSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idExistsKigyoSearchArea_MeisaiTable input:checkbox").each(function(){
        $("#idExistsKigyoSelectoeOption_" + $(this)[0].value).attr("selected", "selected");
	});
	// "選択無し"の選択を外す
	$("#idExistsKigyoSelectoeOption_0").removeAttr("selected");
    $("#idExistsKigyoSelector").trigger("change");
}

// 企業複数選択のチェックボックスボタンを全選択解除する
function cfExistsKigyoMultiSelectCheckBox_AllCheckOff() {
	$("#idExistsKigyoSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idExistsKigyoSearchArea_MeisaiTable input:checkbox").each(function(){
        $("#idExistsKigyoSelectoeOption_" + $(this)[0].value).removeAttr("selected");
	});
    $("#idExistsKigyoSelectoeOption_0").attr("selected", "selected");
    $("#idExistsKigyoSelector").trigger("change");
}

function cfExistsKigyoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmExistsKigyoListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmExistsKigyoListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmExistsKigyoListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmExistsKigyoListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmExistsKigyoListSearch.txtCodeFrom","document.frmExistsKigyoListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmExistsKigyoListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
