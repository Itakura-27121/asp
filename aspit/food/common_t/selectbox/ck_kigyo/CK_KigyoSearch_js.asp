<!-- CK_KigyoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: CK_KigyoSelect_js.asp
'*  機能概要		: 企業検索共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeCK_KigyoSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeCK_KigyoSearchHeader()
'*  機能概要	: 企業検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/ck_kigyo/CK_KigyoSearch.js"></script>
<script type="text/javascript">
<!--

var agCK_KigyoSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agCK_KigyoSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var agCK_KigyoSearch_LogonUserId   = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agCK_KigyoSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agCK_KigyoSearch_TenpoKbn 	  = "1";			// 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agCK_KigyoSearch_LayerTop      = ""            // 企業検索レイヤーのTOP位置
var agCK_KigyoSearch_LayerLeft     = ""            // 企業検索レイヤーのLEFT位置
var agCK_KigyoSelect_TenpoTankaFlg = "";			// 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agCK_KigyoSearch_DispMaxCnt;
var agCK_KigyoSearch_CodeFrom;
var agCK_KigyoSearch_CodeTo;
var agCK_KigyoSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".CK_KigyoSecondSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agCK_KigyoSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agCK_KigyoSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agCK_KigyoSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agCK_KigyoSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKbn").size()     != 0) {agCK_KigyoSearch_TenpoKbn     = $("#idSelect_Common_TenpoKbn").val();}
		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agCK_KigyoSelect_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
		if ($("#idSearch_CK_Kigyo_LayerTop").size()      != 0) {agCK_KigyoSearch_LayerTop     = $("#idSearch_CK_Kigyo_LayerTop").val();}
		if ($("#idSearch_CK_Kigyo_LayerLeft").size()     != 0) {agCK_KigyoSearch_LayerLeft    = $("#idSearch_CK_Kigyo_LayerLeft").val();}
    }
    
    // 企業検索ボタン押下時処理
    $(".CK_KigyoSecondSearchAreaOpener").click(function(){
		cfInitializeCK_KigyoSearchArea();
		// 企業検索レイヤーを表示
		if ((agCK_KigyoSearch_LayerTop != "") && (agCK_KigyoSearch_LayerLeft != "")) {
			cfOpenPopupSecond("idCK_KigyoSecondSearchArea", agCK_KigyoSearch_LayerTop, agCK_KigyoSearch_LayerLeft);
		} else if (agCK_KigyoSearch_LayerTop != "") {
			cfOpenPopupSecond("idCK_KigyoSecondSearchArea", agCK_KigyoSearch_LayerTop);
		} else if (agCK_KigyoSearch_LayerLeft != "") {
			cfOpenPopupSecond("idCK_KigyoSecondSearchArea", undefined, agCK_KigyoSearch_LayerLeft);
		} else {
			cfOpenPopupSecond("idCK_KigyoSecondSearchArea");
		}
    })
	
})

// 企業検索画面の初期化
function cfInitializeCK_KigyoSearchArea() {
	document.frmCK_KigyoListSearch.reset();
	$("#idCK_KigyoSecondSearchArea_MeisaiWrapper").html("");
}

// 企業検索処理
function cfExecuteCK_KigyoSearch(xHoukou, xStartNum) {

	// コマンドボタンを使用不可にする
	$("#idCK_KigyoSecondSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agCK_KigyoSearch_DispMaxCnt = document.frmCK_KigyoListSearch.selDispNum.value;
		agCK_KigyoSearch_CodeFrom   = document.frmCK_KigyoListSearch.txtCodeFrom.value;
		agCK_KigyoSearch_CodeTo     = document.frmCK_KigyoListSearch.txtCodeTo.value;
		agCK_KigyoSearch_Name       = document.frmCK_KigyoListSearch.txtName.value;
	}
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
//	if ($("#idCK_KigyoSelector").size() != 0) { xSelKigyoCd = $("#idCK_KigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif_CK_Kigyo").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCK_KigyoSecondSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/ck_kigyo/CK_KigyoSearch_ajax.asp"
		 , {  Mode				: agCK_KigyoSearch_Mode
		    , LogonKigyoCd		: agCK_KigyoSearch_LogonKigyoCd
		    , LogonId			: agCK_KigyoSearch_LogonUserId
		    , KintnDay			: agCK_KigyoSearch_KitenDay
		    , hidKigyoKbn		: agCK_KigyoSearch_TenpoKbn
		    , CodeFrom			: agCK_KigyoSearch_CodeFrom
		    , CodeTo			: agCK_KigyoSearch_CodeTo
		    , Name				: cfCK_KigyoSearch_EscapeSJIS(agCK_KigyoSearch_Name)
		    , DispMaxCnt		: agCK_KigyoSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idCK_KigyoSelector").attr("multiple")
		    , SelectedVal		: $("#idCK_KigyoSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
			, hidTenpoTankaFlg  : agCK_KigyoSelect_TenpoTankaFlg		    
		   }
         , function(text, status) {cfExecuteCK_KigyoSearch_CallBack(text, status);}
        );
}
// 企業検索処理(コールバック)
function cfExecuteCK_KigyoSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_CK_Kigyo").hide();
	if (status == "success") {
		$("#idCK_KigyoSecondSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 企業選択時処理
function cfOnClickSelectedCK_KigyoLink(xIndex) {
	$("#idCK_KigyoSelector").val(xIndex);
	$("#idCK_KigyoSelector").trigger("change");
	cfClosePopupSecond();
}

// 企業複数選択のチェックボックス押下時処理
function cfOnChangeCK_KigyoMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idCK_KigyoSelectorOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idCK_KigyoSelectorOption_0").removeAttr("selected");
	} else {
		$("#idCK_KigyoSelectorOption_" + xObj.value).removeAttr("selected");
		// 選択企業が存在しない場合は"選択無し"を選択する
		if ($("#idCK_KigyoSelector").val() == null) {
			$("#idCK_KigyoSelectorOption_0").attr("selected", "selected");
		}
	}
}

// 企業複数選択のチェックボックスボタンを全選択する
function cfCK_KigyoMultiSelectCheckBox_AllCheck() {
	$("#idCK_KigyoSecondSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idCK_KigyoSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeCK_KigyoMultiSelectCheckBox($(this)[0]);
	});
}

// 企業複数選択のチェックボックスボタンを全選択解除する
function cfCK_KigyoMultiSelectCheckBox_AllCheckOff() {
	$("#idCK_KigyoSecondSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idCK_KigyoSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeCK_KigyoMultiSelectCheckBox($(this)[0]);
	});
}

function cfCK_KigyoSelectInputCheck() {

	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmCK_KigyoListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmCK_KigyoListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmCK_KigyoListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmCK_KigyoListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmCK_KigyoListSearch.txtCodeFrom","document.frmCK_KigyoListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmCK_KigyoListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
