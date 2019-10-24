<!-- Rev 12.11.7 ShiiresakiSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名	: ShiiresakiSearch_js.asp
'*  機能概要		: 仕入先セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>

<%
Sub csIncludeShiiresakiSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeShiiresakiSearchHeader()
'*  機能概要	: 仕入先検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>
<script type="text/javascript" src="shiiresaki/ShiiresakiSearch.js"></script>
<script type="text/javascript">
<!--

var agShiiresakiSearch_Mode          = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agShiiresakiSearch_LogonKigyoCd  = "";           // ﾛｸﾞｵﾝ企業CD
var agShiiresakiSearch_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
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
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agShiiresakiSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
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
	$("#idShiiresakiSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agShiiresakiSearch_DispMaxCnt = document.frmShiiresakiListSearch.selDispNum.value;
		agShiiresakiSearch_CodeFrom   = document.frmShiiresakiListSearch.txtCodeFrom.value;
		agShiiresakiSearch_CodeTo     = document.frmShiiresakiListSearch.txtCodeTo.value;
		agShiiresakiSearch_Name       = document.frmShiiresakiListSearch.txtName.value;
	}
	// 選択設定単位取得
	var xSetteiTani = $("input[name=rdoSettingMode]:checked").val();
	// 選択店舗CD取得
	var xSelTenpoCd = "0";
	if ($("#idTenpoSelector").size() != 0) {
		if ($("#idTenpoSelector").val() != null) {
			xSelTenpoCd = $("#idTenpoSelector").val();
		}
	}
	// 待ち画像表示
    $("#idAjaxWaitGif_Shiiresaki").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idShiiresakiSearchArea_MeisaiWrapper").load
		(  "shiiresaki/ShiiresakiSearch_ajax.asp"
		 , {  Mode				: agShiiresakiSearch_Mode
		    , LogonKigyoCd		: agShiiresakiSearch_LogonKigyoCd
		    , KintnDay			: agShiiresakiSearch_KitenDay
		    , CodeFrom			: agShiiresakiSearch_CodeFrom
		    , CodeTo			: agShiiresakiSearch_CodeTo
		    , Name				: cfShiiresakiSearch_EscapeSJIS(agShiiresakiSearch_Name)
		    , DispMaxCnt		: agShiiresakiSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , hidSetteiTani     : xSetteiTani
		    , hidSelTenpoCd     : xSelTenpoCd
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
		$("#idShiiresakiSearchArea image").removeAttr("disabled");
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
