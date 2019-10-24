<!-- Rev 11.9.9 DaiBunruiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: DaiBunruiSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.10.23 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeDaiBunruiSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeDaiBunruiSearchHeader()
'*  機能概要	: 店舗検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.10.23 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript" src="DaiBunrui/DaiBunruiSearch.js"></script>
<script type="text/javascript">
<!--

var agDaiBunruiSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agDaiBunruiSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var agDaiBunruiSearch_LogonUserId   = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agDaiBunruiSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agDaiBunruiSearch_TenpoKbn 	 = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agDaiBunruiSearch_LayerTop      = ""            // 大分類検索レイヤーのTOP位置
var agDaiBunruiSearch_LayerLeft     = ""            // 大分類検索レイヤーのLEFT位置

var agDaiBunruiSearch_DispMaxCnt;
var agDaiBunruiSearch_CodeFrom;
var agDaiBunruiSearch_CodeTo;
var agDaiBunruiSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".DaiBunruiSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agDaiBunruiSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agDaiBunruiSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agDaiBunruiSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agDaiBunruiSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKbn").size()     != 0) {agDaiBunruiSearch_TenpoKbn     = $("#idSelect_Common_TenpoKbn").val();}
		if ($("#idSearch_DaiBunrui_LayerTop").size()      != 0) {agDaiBunruiSearch_LayerTop     = $("#idSearch_DaiBunrui_LayerTop").val();}
		if ($("#idSearch_DaiBunrui_LayerLeft").size()     != 0) {agDaiBunruiSearch_LayerLeft    = $("#idSearch_DaiBunrui_LayerLeft").val();}
    }
    
    // 大分類検索ボタン押下時処理
    $(".DaiBunruiSearchAreaOpener").click(function(){
		cfInitializeDaiBunruiSearchArea();
		// 大分類検索レイヤーを表示
		if ((agDaiBunruiSearch_LayerTop != "") && (agDaiBunruiSearch_LayerLeft != "")) {
			cfOpenPopup("idDaiBunruiSearchArea", agDaiBunruiSearch_LayerTop, agDaiBunruiSearch_LayerLeft);
		} else if (agDaiBunruiSearch_LayerTop != "") {
			cfOpenPopup("idDaiBunruiSearchArea", agDaiBunruiSearch_LayerTop);
		} else if (agDaiBunruiSearch_LayerLeft != "") {
			cfOpenPopup("idDaiBunruiSearchArea", undefined, agDaiBunruiSearch_LayerLeft);
		} else {
			cfOpenPopup("idDaiBunruiSearchArea");
		}
    })
	
})

// 大分類検索画面の初期化
function cfInitializeDaiBunruiSearchArea() {
	document.frmDaiBunruiListSearch.reset();
	$("#idDaiBunruiSearchArea_MeisaiWrapper").html("");
}

// 大分類検索処理
function cfExecuteDaiBunruiSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idDaiBunruiSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agDaiBunruiSearch_DispMaxCnt = document.frmDaiBunruiListSearch.selDispNum.value;
		agDaiBunruiSearch_CodeFrom   = document.frmDaiBunruiListSearch.txtCodeFrom.value;
		agDaiBunruiSearch_CodeTo     = document.frmDaiBunruiListSearch.txtCodeTo.value;
		agDaiBunruiSearch_Name       = document.frmDaiBunruiListSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif_Daibunrui").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idDaiBunruiSearchArea_MeisaiWrapper").load
		(  "DaiBunrui/DaiBunruiSearch_ajax.asp"
		 , {  Mode				: agDaiBunruiSearch_Mode
		    , LogonKigyoCd		: agDaiBunruiSearch_LogonKigyoCd
		    , LogonId			: agDaiBunruiSearch_LogonUserId
		    , KintnDay			: agDaiBunruiSearch_KitenDay
		    , hidDaiBunruiKbn	: agDaiBunruiSearch_TenpoKbn
		    , CodeFrom			: agDaiBunruiSearch_CodeFrom
		    , CodeTo			: agDaiBunruiSearch_CodeTo
		    , Name				: cfDaiBunruiSearch_EscapeSJIS(agDaiBunruiSearch_Name)
		    , DispMaxCnt		: agDaiBunruiSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idDaiBunruiSelector").attr("multiple")
		    , SelectedVal		: $("#idDaiBunruiSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		    , SelBunsekiGroup	: $("#selBunsekiGroup").val()
		   }
         , function(text, status) {cfExecuteDaiBunruiSearch_CallBack(text, status);}
        );
}
// 大分類検索処理(コールバック)
function cfExecuteDaiBunruiSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_Daibunrui").hide();
	if (status == "success") {
		$("#idDaiBunruiSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 大分類選択時処理
function cfOnClickSelectedDaiBunruiLink(xIndex) {
	$("#idDaiBunruiSelector").val(xIndex);
	$("#idDaiBunruiSelector").trigger("change");
	cfClosePopup();
}

// 大分類複数選択のチェックボックス押下時処理
function cfOnChangeDaiBunruiMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idDaiBunruiSelectoeOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idDaiBunruiSelectoeOption_0").removeAttr("selected");
	} else {
		$("#idDaiBunruiSelectoeOption_" + xObj.value).removeAttr("selected");
		// 選択大分類が存在しない場合は"選択無し"を選択する
		if ($("#idDaiBunruiSelector").val() == null) {
			$("#idDaiBunruiSelectoeOption_0").attr("selected", "selected");
		}
	}
}

// 大分類複数選択のチェックボックスボタンを全選択する
function cfDaiBunruiMultiSelectCheckBox_AllCheck() {
	$("#idDaiBunruiSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idDaiBunruiSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeDaiBunruiMultiSelectCheckBox($(this)[0]);
	});
}

// 大分類複数選択のチェックボックスボタンを全選択解除する
function cfDaiBunruiMultiSelectCheckBox_AllCheckOff() {
	$("#idDaiBunruiSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idDaiBunruiSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeDaiBunruiMultiSelectCheckBox($(this)[0]);
	});
}

function cfFcDaiBunruiSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmDaiBunruiListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmDaiBunruiListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmDaiBunruiListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmDaiBunruiListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmDaiBunruiListSearch.txtCodeFrom","document.frmDaiBunruiListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmDaiBunruiListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
