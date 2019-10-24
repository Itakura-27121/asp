<!-- ShiiresakiSearch_js.asp -->
<%
'************************************************************************
'*  モジュール名	: ShiiresakiSearch_js.asp
'*  機能概要		: 仕入先セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Sub asIncludeShiiresakiSearchHeader()
'************************************************************************
'*  関数名			: Sub asIncludeShiiresakiSearchHeader()
'*  機能概要		: 仕入先検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数			: 無し
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript" src="../../ts/tsf260/shiiresaki/ShiiresakiSearch.js"></script>
<script type="text/javascript">
<!--

var apShiiresakiSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var apShiiresakiSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var apShiiresakiSearch_LogonUserId   = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var apShiiresakiSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var apShiiresakiSearch_TenpoKbn      = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var apShiiresakiSearch_LayerTop      = ""            // 仕入先検索レイヤーのTOP位置
var apShiiresakiSearch_LayerLeft     = ""            // 仕入先検索レイヤーのLEFT位置
var apShiiresakiSearch_HideIdName    = "";           // レイヤー表示時に非表示にするｵﾌﾞｼﾞｪｸﾄID名(Android 2.x系のみ非表示になる)

var apShiiresakiSearch_DispMaxCnt;
var apShiiresakiSearch_CodeFrom;
var apShiiresakiSearch_CodeTo;
var apShiiresakiSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".ShiiresakiSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {apShiiresakiSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {apShiiresakiSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {apShiiresakiSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {apShiiresakiSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {apShiiresakiSearch_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSearch_Shiiresaki_LayerTop").size()      != 0) {apShiiresakiSearch_LayerTop     = $("#idSearch_Shiiresaki_LayerTop").val();}
		if ($("#idSearch_Shiiresaki_LayerLeft").size()     != 0) {apShiiresakiSearch_LayerLeft    = $("#idSearch_Shiiresaki_LayerLeft").val();}
		if ($("#idSelect_Shiiresaki_HideIdName").size()     != 0) {apShiiresakiSearch_HideIdName   = $("#idSelect_Shiiresaki_HideIdName").val();}
    }
    
    // 仕入先検索ボタン押下時処理
    $(".ShiiresakiSearchAreaOpener").click(function(){
		afInitializeShiiresakiSearchArea();
		// レイヤー表示の初期処理
		agOpenPopupHideIdName = apShiiresakiSearch_HideIdName;
		// 仕入先検索レイヤーを表示
		if ((apShiiresakiSearch_LayerTop != "") && (apShiiresakiSearch_LayerLeft != "")) {
			cfOpenPopup("idShiiresakiSearchArea", apShiiresakiSearch_LayerTop, apShiiresakiSearch_LayerLeft);
		} else if (apShiiresakiSearch_LayerTop != "") {
			cfOpenPopup("idShiiresakiSearchArea", apShiiresakiSearch_LayerTop);
		} else if (apShiiresakiSearch_LayerLeft != "") {
			cfOpenPopup("idShiiresakiSearchArea", undefined, apShiiresakiSearch_LayerLeft);
		} else {
			cfOpenPopup("idShiiresakiSearchArea");
		}
    })
	
})

// 仕入先検索画面の初期化
function afInitializeShiiresakiSearchArea() {
	document.frmShiiresakiListSearch.reset();
	$("#idShiiresakiSearchArea_MeisaiWrapper").html("");
}

// 仕入先検索処理
function afExecuteShiiresakiSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idShiiresakiSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		apShiiresakiSearch_DispMaxCnt = document.frmShiiresakiListSearch.selDispNum.value;
		apShiiresakiSearch_CodeFrom   = document.frmShiiresakiListSearch.txtCodeFrom.value;
		apShiiresakiSearch_CodeTo     = document.frmShiiresakiListSearch.txtCodeTo.value;
		apShiiresakiSearch_Name       = document.frmShiiresakiListSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idShiiresakiSearchArea_MeisaiWrapper").load
		(  "../../ts/tsf260/shiiresaki/ShiiresakiSearch_ajax.asp"
		 , {  Mode				: apShiiresakiSearch_Mode
		    , LogonKigyoCd		: apShiiresakiSearch_LogonKigyoCd
		    , LogonId			: apShiiresakiSearch_LogonUserId
		    , KitenDay			: apShiiresakiSearch_KitenDay
		    , hidTenpoKbn		: apShiiresakiSearch_TenpoKbn
		    , CodeFrom			: apShiiresakiSearch_CodeFrom
		    , CodeTo			: apShiiresakiSearch_CodeTo
		    , Name				: afShiiresakiSearch_EscapeSJIS(apShiiresakiSearch_Name)
		    , DispMaxCnt		: apShiiresakiSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idShiiresakiSelector").attr("multiple")
		    , SelectedVal		: $("#idShiiresakiSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		   }
         , function(text, status) {afExecuteShiiresakiSearch_CallBack(text, status);}
        );
}
// 仕入先検索処理(コールバック)
function afExecuteShiiresakiSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idShiiresakiSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
<%
'	} else {
'		alert(text.substring(text.length - 1000));
%>
	}
}



// 仕入先選択時処理
function afOnClickSelectedShiiresakiLink(xIndex) {
	$("#idShiiresakiSelector").val(xIndex);
	$("#idShiiresakiSelector").trigger("change");
	cfClosePopup();
}

// 仕入先複数選択のチェックボックス押下時処理
function afOnChangeShiiresakiMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$(".optShiiresakiSelectOption[value='" + xObj.value + "']").attr("selected", "selected");
		$(".chkShiiresakiSearchResult[value='" + xObj.value + "']").attr("checked", "checked");
		// "選択無し"の選択を外す
		$("#idShiiresakiSelectoeOption_0").removeAttr("selected");
	} else {
		$(".optShiiresakiSelectOption[value='" + xObj.value + "']").removeAttr("selected");
		$(".chkShiiresakiSearchResult[value='" + xObj.value + "']").removeAttr("checked");
		// 選択仕入先が存在しない場合は"選択無し"を選択する
		if ($("#idShiiresakiSelector").val() == null) {
			$("#idShiiresakiSelectoeOption_0").attr("selected", "selected");
		}
	}
}

// 仕入先複数選択のチェックボックスボタンを全選択する
function afShiiresakiMultiSelectCheckBox_AllCheck() {
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").each(function(){
		afOnChangeShiiresakiMultiSelectCheckBox($(this)[0]);
	});
}

// 仕入先複数選択のチェックボックスボタンを全選択解除する
function afShiiresakiMultiSelectCheckBox_AllCheckOff() {
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idShiiresakiSearchArea_MeisaiTable input:checkbox").each(function(){
		afOnChangeShiiresakiMultiSelectCheckBox($(this)[0]);
	});
}

function afFcShiiresakiSelectInputCheck() {
	// 全角から半角へ変更(From)
	cfConvertToHankaku(document.frmShiiresakiListSearch.txtCodeFrom);
	// 数値チェック(From)
	if (!cfValidateIsCode(document.frmShiiresakiListSearch.txtCodeFrom, 1)) {
		return false;
	}
	// 全角から半角へ変更(To)
	cfConvertToHankaku(document.frmShiiresakiListSearch.txtCodeTo);
	// 数値チェック(To)
	if (!cfValidateIsCode(document.frmShiiresakiListSearch.txtCodeTo, 1)) {
		return false;
	}
	// 大小比較チェック
	if (!cfValidateNumCompare(document.frmShiiresakiListSearch.txtCodeFrom, document.frmShiiresakiListSearch.txtCodeTo)) {
		return false;
	}
	// 名称検索SQLチェック
	cfValidateSQL(document.frmShiiresakiListSearch.txtName);
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
