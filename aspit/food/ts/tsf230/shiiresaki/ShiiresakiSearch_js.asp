<!-- ShiiresakiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: ShiiresakiSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.10.23 新規作成 By 高木
'*                  : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************
%>

<%
Sub csIncludeShiiresakiSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeShiiresakiSearchHeader()
'*  機能概要	: 仕入先検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.10.23 新規作成 By 高木
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************
%>
<script type="text/javascript" src="../tsf230/shiiresaki/ShiiresakiSearch.js"></script>
<script type="text/javascript">
<!--

var agShiiresakiSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agShiiresakiSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var agShiiresakiSearch_LogonUserId   = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agShiiresakiSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agShiiresakiSearch_TenpoKbn 	 = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agShiiresakiSearch_LayerTop      = ""            // 仕入先検索レイヤーのTOP位置
var agShiiresakiSearch_LayerLeft     = ""            // 仕入先検索レイヤーのLEFT位置

var agShiiresakiSearch_DispMaxCnt;
var agShiiresakiSearch_CodeFrom;
var agShiiresakiSearch_CodeTo;
var agShiiresakiSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".ShiiresakiSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agShiiresakiSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agShiiresakiSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agShiiresakiSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agShiiresakiSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKbn").size()     != 0) {agShiiresakiSearch_TenpoKbn     = $("#idSelect_Common_TenpoKbn").val();}
		if ($("#idSearch_Shiiresaki_LayerTop").size()      != 0) {agShiiresakiSearch_LayerTop     = $("#idSearch_Shiiresaki_LayerTop").val();}
		if ($("#idSearch_Shiiresaki_LayerLeft").size()     != 0) {agShiiresakiSearch_LayerLeft    = $("#idSearch_Shiiresaki_LayerLeft").val();}
    }
    
    // 仕入先検索ボタン押下時処理
    $(".ShiiresakiSearchAreaOpener").click(function(){
		cfInitializeShiiresakiSearchArea();
		// 仕入先検索レイヤーを表示
		if ((agShiiresakiSearch_LayerTop != "") && (agShiiresakiSearch_LayerLeft != "")) {
			cfOpenPopup("idShiiresakiSearchArea", agShiiresakiSearch_LayerTop, agShiiresakiSearch_LayerLeft);
		} else if (agShiiresakiSearch_LayerTop != "") {
			cfOpenPopup("idShiiresakiSearchArea", agShiiresakiSearch_LayerTop);
		} else if (agShiiresakiSearch_LayerLeft != "") {
			cfOpenPopup("idShiiresakiSearchArea", undefined, agShiiresakiSearch_LayerLeft);
		} else {
			cfOpenPopup("idShiiresakiSearchArea");
		}
    })
	
})

// 仕入先検索画面の初期化
function cfInitializeShiiresakiSearchArea() {
	document.frmShiiresakiListSearch.reset();
	$("#idShiiresakiSearchArea_MeisaiWrapper").html("");
}

// 仕入先検索処理
function cfExecuteShiiresakiSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idShiiresakiSearchArea image").prop("disabled", true);
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agShiiresakiSearch_DispMaxCnt = document.frmShiiresakiListSearch.selDispNum.value;
		agShiiresakiSearch_CodeFrom   = document.frmShiiresakiListSearch.txtCodeFrom.value;
		agShiiresakiSearch_CodeTo     = document.frmShiiresakiListSearch.txtCodeTo.value;
		agShiiresakiSearch_Name       = document.frmShiiresakiListSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
//	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif_Shiiresaki").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	$("#idShiiresakiSearchArea_MeisaiWrapper").load
		(  "../tsf230/shiiresaki/ShiiresakiSearch_ajax.asp"
		 , {  Mode				: agShiiresakiSearch_Mode
		    , LogonKigyoCd		: agShiiresakiSearch_LogonKigyoCd
		    , LogonId			: agShiiresakiSearch_LogonUserId
		    , KintnDay			: agShiiresakiSearch_KitenDay
		    , hidShiiresakiKbn	: agShiiresakiSearch_TenpoKbn
		    , CodeFrom			: agShiiresakiSearch_CodeFrom
		    , CodeTo			: agShiiresakiSearch_CodeTo
		    , Name				: cfShiiresakiSearch_EscapeSJIS(agShiiresakiSearch_Name)
		    , DispMaxCnt		: agShiiresakiSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idShiiresakiSelector").attr("multiple")
		    , SelectedVal		: $("#idShiiresakiSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		   }
         , function(text, status) {cfExecuteShiiresakiSearch_CallBack(text, status);}
        );
}
// 仕入先検索処理(コールバック)
function cfExecuteShiiresakiSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_Shiiresaki").hide();
	if (status == "success") {
		$("#idShiiresakiSearchArea image").prop("disabled",false);
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 仕入先選択時処理
function cfOnClickSelectedShiiresakiLink(xIndex) {
	$("#idShiiresakiSelector").val(xIndex);
	$("#idShiiresakiSelector").trigger("change");
	cfClosePopup();
}

// 仕入先複数選択のチェックボックス押下時処理
function cfOnChangeShiiresakiMultiSelectCheckBox(xObj) {

	if (xObj.checked == true) {
		$("#idShiiresakiSelectoeOption_" + xObj.value).prop("selected",true);
		// "全ての仕入先"の選択を外す
		$("#idShiiresakiSelectoeOption_0").prop("selected",false);
	} else {
		$("#idShiiresakiSelectoeOption_" + xObj.value).prop("selected",false);
		// 選択仕入先が存在しない場合は"全ての仕入先"を選択する
		if ($("#idShiiresakiSelector").val() == null) {
			$("#idShiiresakiSelectoeOption_0").prop("selected",true);
		}
	}
}

// 仕入先複数選択のチェックボックスボタンを全選択する
function cfShiiresakiMultiSelectCheckBox_AllCheck() {
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").prop("checked", true);
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeShiiresakiMultiSelectCheckBox($(this)[0]);
	});
}

// 仕入先複数選択のチェックボックスボタンを全選択解除する
function cfShiiresakiMultiSelectCheckBox_AllCheckOff() {
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").prop("checked",false);
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeShiiresakiMultiSelectCheckBox($(this)[0]);
	});
}

function cfFcShiiresakiSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmShiiresakiListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmShiiresakiListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmShiiresakiListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmShiiresakiListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmShiiresakiListSearch.txtCodeFrom","document.frmShiiresakiListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmShiiresakiListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
