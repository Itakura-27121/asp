<!-- Rev 17.6.6 FCSorSearch_js.asp -->
<%
'************************************************************************
'*  モジュール名	: FCSorSearch_js.asp
'*  機能概要		: FCｻﾞｰ検索共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.11 新規作成 By 高木
'*  更新履歴	    : Rev 12.3.30  レイヤが正しく表示されない不具合を修正 By 田坂
'*                  : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************

Sub csIncludeFCSorSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeFCSorSearchHeader()
'*  機能概要	: FCｻﾞｰ検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.10.23 新規作成 By 高木
'*  更新履歴	: Rev 12.3.30  レイヤが正しく表示されない不具合を修正 By 田坂
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************
%>
<script type="text/javascript" src="../tsf230/fcsor/FCSorSearch.js"></script>
<script type="text/javascript">
<!--

var agFCSorSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agFCSorSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var agFCSorSearch_LogonUserId   = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agFCSorSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agFCSorSearch_TenpoKbn 	  = "1";			// 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agFCSorSearch_LayerTop      = ""            // FCｻﾞｰ検索レイヤーのTOP位置
var agFCSorSearch_LayerLeft     = ""            // FCｻﾞｰ検索レイヤーのLEFT位置
var agFCSorSelect_TenpoTankaFlg = "";			// 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agFCSorSearch_DispMaxCnt;
var agFCSorSearch_CodeFrom;
var agFCSorSearch_CodeTo;
var agFCSorSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".FCSorSecondSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agFCSorSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agFCSorSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agFCSorSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agFCSorSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKbn").size()     != 0) {agFCSorSearch_TenpoKbn     = $("#idSelect_Common_TenpoKbn").val();}
		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agFCSorSelect_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
		if ($("#idSearch_FCSor_LayerTop").size()      != 0) {agFCSorSearch_LayerTop     = $("#idSearch_FCSor_LayerTop").val();}
		if ($("#idSearch_FCSor_LayerLeft").size()     != 0) {agFCSorSearch_LayerLeft    = $("#idSearch_FCSor_LayerLeft").val();}
    }
    
    // FCｻﾞｰ検索ボタン押下時処理
    $(".FCSorSecondSearchAreaOpener").click(function(){
		cfInitializeFCSorSearchArea();
		// FCｻﾞｰ検索レイヤーを表示
		if ((agFCSorSearch_LayerTop != "") && (agFCSorSearch_LayerLeft != "")) {
			cfOpenPopup("idFCSorSecondSearchArea", agFCSorSearch_LayerTop, agFCSorSearch_LayerLeft);
		} else if (agFCSorSearch_LayerTop != "") {
			cfOpenPopup("idFCSorSecondSearchArea", agFCSorSearch_LayerTop);
		} else if (agFCSorSearch_LayerLeft != "") {
			cfOpenPopup("idFCSorSecondSearchArea", undefined, agFCSorSearch_LayerLeft);
		} else {
			cfOpenPopup("idFCSorSecondSearchArea");
		}
    })
	
})

// FCｻﾞｰ検索画面の初期化
function cfInitializeFCSorSearchArea() {
	document.frmFCSorListSearch.reset();
	$("#idFCSorSecondSearchArea_MeisaiWrapper").html("");
}

// FCｻﾞｰ検索処理
function cfExecuteFCSorSearch(xHoukou, xStartNum) {

	// コマンドボタンを使用不可にする
	$("#idFCSorSecondSearchArea image").prop("disabled",true);
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agFCSorSearch_DispMaxCnt = document.frmFCSorListSearch.selDispNum.value;
		agFCSorSearch_CodeFrom   = document.frmFCSorListSearch.txtCodeFrom.value;
		agFCSorSearch_CodeTo     = document.frmFCSorListSearch.txtCodeTo.value;
		agFCSorSearch_Name       = document.frmFCSorListSearch.txtName.value;
	}
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
//	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif_FC").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idFCSorSecondSearchArea_MeisaiWrapper").load
		(  "../tsf230/fcsor/FCSorSearch_ajax.asp"
		 , {  Mode				: agFCSorSearch_Mode
		    , LogonKigyoCd		: agFCSorSearch_LogonKigyoCd
		    , LogonId			: agFCSorSearch_LogonUserId
		    , KintnDay			: agFCSorSearch_KitenDay
		    , hidFCSorKbn		: agFCSorSearch_TenpoKbn
		    , CodeFrom			: agFCSorSearch_CodeFrom
		    , CodeTo			: agFCSorSearch_CodeTo
		    , Name				: cfFCSorSearch_EscapeSJIS(agFCSorSearch_Name)
		    , DispMaxCnt		: agFCSorSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idKigyoSelector").attr("multiple")
		    , SelectedVal		: $("#idKigyoSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
			, hidTenpoTankaFlg  : agFCSorSelect_TenpoTankaFlg		    
		   }
         , function(text, status) {cfExecuteFCSorSearch_CallBack(text, status);}
        );
}
// FCｻﾞｰ検索処理(コールバック)
function cfExecuteFCSorSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_FC").hide();
	if (status == "success") {
		$("#idFCSorSecondSearchArea image").prop("disabled",false);
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// FCｻﾞｰ選択時処理
function cfOnClickSelectedFCSorLink(xIndex) {
	$("#idKigyoSelector").val(xIndex);
	$("#idKigyoSelector").trigger("change");
	cfClosePopup();
}

// FCｻﾞｰ複数選択のチェックボックス押下時処理
function cfOnChangeFCSorMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idKigyoSelectorOption_" + xObj.value).prop("selected",true);
		// "全ての企業"の選択を外す
		$("#idKigyoSelectorOption_0").prop("selected",false);
	} else {
		$("#idKigyoSelectorOption_" + xObj.value).prop("selected",false);
		// 選択FCｻﾞｰが存在しない場合は"全ての企業"を選択する
		if ($("#idKigyoSelector").val() == null) {
			$("#idKigyoSelectorOption_0").prop("selected",true);
		}
	}
}

// FCｻﾞｰ複数選択のチェックボックスボタンを全選択する
function cfFCSorMultiSelectCheckBox_AllCheck() {
	$("#idFCSorSecondSearchArea_MeisaiTable input:checkbox").prop("checked", true);
	$("#idFCSorSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeFCSorMultiSelectCheckBox($(this)[0]);
	});
}

// FCｻﾞｰ複数選択のチェックボックスボタンを全選択解除する
function cfFCSorMultiSelectCheckBox_AllCheckOff() {
	$("#idFCSorSecondSearchArea_MeisaiTable input:checkbox").prop("checked",false);
	$("#idFCSorSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeFCSorMultiSelectCheckBox($(this)[0]);
	});
}

function cfFcFCSorSelectInputCheck() {

	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmFCSorListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmFCSorListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmFCSorListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmFCSorListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmFCSorListSearch.txtCodeFrom","document.frmFCSorListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmFCSorListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
