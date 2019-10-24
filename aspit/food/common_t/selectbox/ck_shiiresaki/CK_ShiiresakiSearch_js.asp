<!-- CK_ShiiresakiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: CK_ShiiresakiSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeCK_ShiiresakiSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeCK_ShiiresakiSearchHeader()
'*  機能概要	: 仕入先検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/ck_shiiresaki/CK_ShiiresakiSearch.js"></script>
<script type="text/javascript">
<!--

var agCK_ShiiresakiSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agCK_ShiiresakiSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var agCK_ShiiresakiSelect_LogonTenpoCd 	= "";           // ﾛｸﾞｵﾝ店舗CD
var agCK_ShiiresakiSearch_LogonUserId   = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agCK_ShiiresakiSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agCK_ShiiresakiSelect_KigyoKbn     	= "";           // 企業区分
var agCK_ShiiresakiSearch_TenpoKbn 	 	= "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agCK_ShiiresakiSearch_LayerTop      = ""            // 仕入先検索レイヤーのTOP位置
var agCK_ShiiresakiSearch_LayerLeft     = ""            // 仕入先検索レイヤーのLEFT位置

var agCK_ShiiresakiSearch_DispMaxCnt;
var agCK_ShiiresakiSearch_CodeFrom;
var agCK_ShiiresakiSearch_CodeTo;
var agCK_ShiiresakiSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".CK_ShiiresakiSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agCK_ShiiresakiSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agCK_ShiiresakiSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonTenpoCd").size() != 0) {agCK_ShiiresakiSelect_LogonTenpoCd = $("#idSelect_Common_LogonTenpoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agCK_ShiiresakiSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agCK_ShiiresakiSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_KigyoKubun").size()   != 0) {agCK_ShiiresakiSelect_KigyoKbn     = $("#idSelect_Common_KigyoKubun").val();}
		if ($("#idSelect_Common_TenpoKbn").size()     != 0) {agCK_ShiiresakiSearch_TenpoKbn     = $("#idSelect_Common_TenpoKbn").val();}
		if ($("#idSearch_CK_Shiiresaki_LayerTop").size()      != 0) {agCK_ShiiresakiSearch_LayerTop     = $("#idSearch_CK_Shiiresaki_LayerTop").val();}
		if ($("#idSearch_CK_Shiiresaki_LayerLeft").size()     != 0) {agCK_ShiiresakiSearch_LayerLeft    = $("#idSearch_CK_Shiiresaki_LayerLeft").val();}
    }
    
    // 仕入先検索ボタン押下時処理
    $(".CK_ShiiresakiSearchAreaOpener").click(function(){
		cfInitializeCK_ShiiresakiSearchArea();
		// 仕入先検索レイヤーを表示
		if ((agCK_ShiiresakiSearch_LayerTop != "") && (agCK_ShiiresakiSearch_LayerLeft != "")) {
			cfOpenPopup("idCK_ShiiresakiSearchArea", agCK_ShiiresakiSearch_LayerTop, agCK_ShiiresakiSearch_LayerLeft);
		} else if (agCK_ShiiresakiSearch_LayerTop != "") {
			cfOpenPopup("idCK_ShiiresakiSearchArea", agCK_ShiiresakiSearch_LayerTop);
		} else if (agCK_ShiiresakiSearch_LayerLeft != "") {
			cfOpenPopup("idCK_ShiiresakiSearchArea", undefined, agCK_ShiiresakiSearch_LayerLeft);
		} else {
			cfOpenPopup("idCK_ShiiresakiSearchArea");
		}
    })
	
})

// 仕入先検索画面の初期化
function cfInitializeCK_ShiiresakiSearchArea() {
	document.frmCK_ShiiresakiListSearch.reset();
	$("#idCK_ShiiresakiSearchArea_MeisaiWrapper").html("");
}

// 仕入先検索処理
function cfExecuteCK_ShiiresakiSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idCK_ShiiresakiSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agCK_ShiiresakiSearch_DispMaxCnt = document.frmCK_ShiiresakiListSearch.selDispNum.value;
		agCK_ShiiresakiSearch_CodeFrom   = document.frmCK_ShiiresakiListSearch.txtCodeFrom.value;
		agCK_ShiiresakiSearch_CodeTo     = document.frmCK_ShiiresakiListSearch.txtCodeTo.value;
		agCK_ShiiresakiSearch_Name       = document.frmCK_ShiiresakiListSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
//	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif_CK_Shiiresaki").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	$("#idCK_ShiiresakiSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/ck_shiiresaki/CK_ShiiresakiSearch_ajax.asp"
		 , {  Mode				: agCK_ShiiresakiSearch_Mode
		    , LogonKigyoCd		: agCK_ShiiresakiSearch_LogonKigyoCd
		    , LogonTenpoCd		: agCK_ShiiresakiSelect_LogonTenpoCd
		    , LogonId			: agCK_ShiiresakiSearch_LogonUserId
		    , KintnDay			: agCK_ShiiresakiSearch_KitenDay
		    , hidKigyoKbn		: agCK_ShiiresakiSelect_KigyoKbn
		    , hidTenpoKbn		: agCK_ShiiresakiSearch_TenpoKbn
		    , CodeFrom			: agCK_ShiiresakiSearch_CodeFrom
		    , CodeTo			: agCK_ShiiresakiSearch_CodeTo
		    , Name				: cfCK_ShiiresakiSearch_EscapeSJIS(agCK_ShiiresakiSearch_Name)
		    , DispMaxCnt		: agCK_ShiiresakiSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idCK_ShiiresakiSelector").attr("multiple")
		    , SelectedVal		: $("#idCK_ShiiresakiSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		   }
         , function(text, status) {cfExecuteCK_ShiiresakiSearch_CallBack(text, status);}
        );
}
// 仕入先検索処理(コールバック)
function cfExecuteCK_ShiiresakiSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_CK_Shiiresaki").hide();
	if (status == "success") {
		$("#idCK_ShiiresakiSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 仕入先選択時処理
function cfOnClickSelectedCK_ShiiresakiLink(xIndex) {
	$("#idCK_ShiiresakiSelector").val(xIndex);
	$("#idCK_ShiiresakiSelector").trigger("change");
	cfClosePopup();
}

// 仕入先複数選択のチェックボックス押下時処理
function cfOnChangeCK_ShiiresakiMultiSelectCheckBox(xObj) {

	if (xObj.checked == true) {
		$("#idCK_ShiiresakiSelectoeOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idCK_ShiiresakiSelectoeOption_0").removeAttr("selected");
	} else {
		$("#idCK_ShiiresakiSelectoeOption_" + xObj.value).removeAttr("selected");
		// 選択仕入先が存在しない場合は"選択無し"を選択する
		if ($("#idCK_ShiiresakiSelector").val() == null) {
			$("#idCK_ShiiresakiSelectoeOption_0").attr("selected", "selected");
		}
	}
}

// 仕入先複数選択のチェックボックスボタンを全選択する
function cfCK_ShiiresakiMultiSelectCheckBox_AllCheck() {
	$("#idCK_ShiiresakiSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idCK_ShiiresakiSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeCK_ShiiresakiMultiSelectCheckBox($(this)[0]);
	});
}

// 仕入先複数選択のチェックボックスボタンを全選択解除する
function cfCK_ShiiresakiMultiSelectCheckBox_AllCheckOff() {
	$("#idCK_ShiiresakiSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idCK_ShiiresakiSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeCK_ShiiresakiMultiSelectCheckBox($(this)[0]);
	});
}

function cfCK_ShiiresakiSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmCK_ShiiresakiListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmCK_ShiiresakiListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmCK_ShiiresakiListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmCK_ShiiresakiListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmCK_ShiiresakiListSearch.txtCodeFrom","document.frmCK_ShiiresakiListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmCK_ShiiresakiListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
