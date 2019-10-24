<!-- Rev 17.6.6 FCOwnerSearch_js.asp -->
<%
'************************************************************************
'*  モジュール名	: FCOwnerSearch_js.asp
'*  機能概要		: FCｵｰﾅｰセレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.10.23 新規作成 By 高木
'*  更新履歴	    : Rev 12.3.30  レイヤが正しく表示されない不具合を修正 By 田坂
'*                  : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************

Sub csIncludeFCOwnerSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeFCOwnerSearchHeader()
'*  機能概要	: FCｵｰﾅｰ検索レイヤー用のHTMLヘッダ内インクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.10.23 新規作成 By 高木
'*  更新履歴	: Rev 12.3.30  レイヤが正しく表示されない不具合を修正 By 田坂
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************
%>
<script type="text/javascript" src="../tsf230/fcowner/FCOwnerSearch.js"></script>
<script type="text/javascript">
<!--

var agFCOwnerSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agFCOwnerSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var agFCOwnerSearch_LogonUserId   = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agFCOwnerSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agFCOwnerSearch_TenpoKbn 	  = "1";           // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agFCOwnerSearch_LayerTop      = ""            // FCｵｰﾅｰ検索レイヤーのTOP位置
var agFCOwnerSearch_LayerLeft     = ""            // FCｵｰﾅｰ検索レイヤーのLEFT位置
var agFCOwnerSelect_TenpoTankaFlg = "";			  // 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agFCOwnerSearch_DispMaxCnt;
var agFCOwnerSearch_CodeFrom;
var agFCOwnerSearch_CodeTo;
var agFCOwnerSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".FCOwnerSecondSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agFCOwnerSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agFCOwnerSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agFCOwnerSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agFCOwnerSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKbn").size()     != 0) {agFCOwnerSearch_TenpoKbn     = $("#idSelect_Common_TenpoKbn").val();}
		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agFCOwnerSelect_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
		if ($("#idSearch_FCOwner_LayerTop").size()      != 0) {agFCOwnerSearch_LayerTop     = $("#idSearch_FCOwner_LayerTop").val();}
		if ($("#idSearch_FCOwner_LayerLeft").size()     != 0) {agFCOwnerSearch_LayerLeft    = $("#idSearch_FCOwner_LayerLeft").val();}
    }
    
    // FCｵｰﾅｰ検索ボタン押下時処理
    $(".FCOwnerSecondSearchAreaOpener").click(function(){
		cfInitializeFCOwnerSearchArea();
		// FCｵｰﾅｰ検索レイヤーを表示
		if ((agFCOwnerSearch_LayerTop != "") && (agFCOwnerSearch_LayerLeft != "")) {
			cfOpenPopup("idFCOwnerSecondSearchArea", agFCOwnerSearch_LayerTop, agFCOwnerSearch_LayerLeft);
		} else if (agFCOwnerSearch_LayerTop != "") {
			cfOpenPopup("idFCOwnerSecondSearchArea", agFCOwnerSearch_LayerTop);
		} else if (agFCOwnerSearch_LayerLeft != "") {
			cfOpenPopup("idFCOwnerSecondSearchArea", undefined, agFCOwnerSearch_LayerLeft);
		} else {
			cfOpenPopup("idFCOwnerSecondSearchArea");
		}
    })
	
})

// FCｵｰﾅｰ検索画面の初期化
function cfInitializeFCOwnerSearchArea() {
	document.frmFCOwnerListSearch.reset();
	$("#idFCOwnerSecondSearchArea_MeisaiWrapper").html("");
}

// FCｵｰﾅｰ検索処理
function cfExecuteFCOwnerSearch(xHoukou, xStartNum) {

	// コマンドボタンを使用不可にする
	$("#idFCOwnerSecondSearchArea image").prop("disabled", true);
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agFCOwnerSearch_DispMaxCnt = document.frmFCOwnerListSearch.selDispNum.value;
		agFCOwnerSearch_CodeFrom   = document.frmFCOwnerListSearch.txtCodeFrom.value;
		agFCOwnerSearch_CodeTo     = document.frmFCOwnerListSearch.txtCodeTo.value;
		agFCOwnerSearch_Name       = document.frmFCOwnerListSearch.txtName.value;
	}
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif_FC").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idFCOwnerSecondSearchArea_MeisaiWrapper").load
		(  "fcowner/FCOwnerSearch_ajax.asp"
		 , {  Mode				: agFCOwnerSearch_Mode
		    , LogonKigyoCd		: agFCOwnerSearch_LogonKigyoCd
		    , LogonId			: agFCOwnerSearch_LogonUserId
		    , KintnDay			: agFCOwnerSearch_KitenDay
		    , hidFCOwnerKbn		: agFCOwnerSearch_TenpoKbn
		    , CodeFrom			: agFCOwnerSearch_CodeFrom
		    , CodeTo			: agFCOwnerSearch_CodeTo
		    , Name				: cfFCOwnerSearch_EscapeSJIS(agFCOwnerSearch_Name)
		    , DispMaxCnt		: agFCOwnerSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idFCOwnerSelector").attr("multiple")
		    , SelectedVal		: $("#idFCOwnerSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
			, hidTenpoTankaFlg  : agFCOwnerSelect_TenpoTankaFlg		    
		   }
         , function(text, status) {cfExecuteFCOwnerSearch_CallBack(text, status);}
        );
}
// FCｵｰﾅｰ検索処理(コールバック)
function cfExecuteFCOwnerSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_FC").hide();
	if (status == "success") {
		$("#idFCOwnerSecondSearchArea image").prop("disabled",false);
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// FCｵｰﾅｰ選択時処理
function cfOnClickSelectedFCOwnerLink(xIndex) {
	$("#idFCOwnerSelector").val(xIndex);
	$("#idFCOwnerSelector").trigger("change");
	cfClosePopup();
}

// FCｵｰﾅｰ複数選択のチェックボックス押下時処理
function cfOnChangeFCOwnerMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idFCOwnerSelectoeOption_" + xObj.value).prop("selected",true);
		// "全ての企業"の選択を外す
		$("#idFCOwnerSelectoeOption_0").prop("selected",false);
	} else {
		$("#idFCOwnerSelectoeOption_" + xObj.value).prop("selected",false);
		// 選択FCｵｰﾅｰが存在しない場合は"全ての企業"を選択する
		if ($("#idFCOwnerSelector").val() == null) {
			$("#idFCOwnerSelectoeOption_0").prop("selected",true);
		}
	}
}

// FCｵｰﾅｰ複数選択のチェックボックスボタンを全選択する
function cfFCOwnerMultiSelectCheckBox_AllCheck() {
	$("#idFCOwnerSecondSearchArea_MeisaiTable input:checkbox").prop("checked", true);
	$("#idFCOwnerSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeFCOwnerMultiSelectCheckBox($(this)[0]);
	});
}

// FCｵｰﾅｰ複数選択のチェックボックスボタンを全選択解除する
function cfFCOwnerMultiSelectCheckBox_AllCheckOff() {
	$("#idFCOwnerSecondSearchArea_MeisaiTable input:checkbox").prop("checked",false);
	$("#idFCOwnerSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeFCOwnerMultiSelectCheckBox($(this)[0]);
	});
}

function cfFcFCOwnerSelectInputCheck() {

	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmFCOwnerListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmFCOwnerListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmFCOwnerListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmFCOwnerListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmFCOwnerListSearch.txtCodeFrom","document.frmFCOwnerListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmFCOwnerListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
