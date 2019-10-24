<!-- Rev 11.11.22 S_TenpoSearch_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: S_TenpoSearch_js.asp
'*  機能概要　　　: 店舗セレクト共通Javascript処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
%>

<%
Sub csIncludeSTenpoSearchHeader()
'************************************************************************
'*  関数名　　: Sub csIncludeSTenpoSearchHeader()
'*  機能概要　: 企業検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/s_tenpo/S_TenpoSearch.js"></script>
<script type="text/javascript">
<!--

var agSTenpoSearch_Mode          = "0";	// モード(0:M_企業仕入先から取得)
var agSTenpoSearch_LogonShiireCd = "";	// ﾛｸﾞｵﾝ仕入先CD
var agSTenpoSearch_LogonEigyoCd  = "";	// ﾛｸﾞｵﾝ営業所CD
var agSTenpoSearch_LayerTop      = "";	// 店舗検索レイヤーのTOP位置
var agSTenpoSearch_LayerLeft     = "";	// 店舗検索レイヤーのLEFT位置

var agSTenpoSearch_DispMaxCnt;
var agSTenpoSearch_CodeFrom;
var agSTenpoSearch_CodeTo;
var agSTenpoSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".STenpoSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()          != 0) {agSTenpoSearch_Mode          = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonShiireCd").size() != 0) {agSTenpoSearch_LogonShiireCd = $("#idSelect_Common_LogonShiireCd").val();}
		if ($("#idSelect_Common_LogonEigyoCd").size()  != 0) {agSTenpoSearch_LogonEigyoCd  = $("#idSelect_Common_LogonEigyoCd").val();}
		if ($("#idSearch_STenpo_LayerTop").size()      != 0) {agSTenpoSearch_LayerTop      = $("#idSearch_STenpo_LayerTop").val();}
		if ($("#idSearch_STenpo_LayerLeft").size()     != 0) {agSTenpoSearch_LayerLeft     = $("#idSearch_STenpo_LayerLeft").val();}
    }
    
    // 店舗検索ボタン押下時処理
    $(".STenpoSearchAreaOpener").click(function(){
		cfInitializeSTenpoSearchArea();
		// 店舗検索レイヤーを表示
		if ((agSTenpoSearch_LayerTop != "") && (agSTenpoSearch_LayerLeft != "")) {
			cfOpenPopup("idSTenpoSearchArea", agSTenpoSearch_LayerTop, agSTenpoSearch_LayerLeft);
		} else if (agSTenpoSearch_LayerTop != "") {
			cfOpenPopup("idSTenpoSearchArea", agSTenpoSearch_LayerTop);
		} else if (agSTenpoSearch_LayerLeft != "") {
			cfOpenPopup("idSTenpoSearchArea", undefined, agSTenpoSearch_LayerLeft);
		} else {
			cfOpenPopup("idSTenpoSearchArea");
		}
    })
	
})

// 店舗検索画面の初期化
function cfInitializeSTenpoSearchArea() {
	document.frmSTenpoListSearch.reset();
	$("#idSTenpoSearchArea_MeisaiWrapper").html("");
}

// 店舗検索処理
function cfExecuteSTenpoSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idSTenpoSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agSTenpoSearch_DispMaxCnt = document.frmSTenpoListSearch.selDispNum.value;
		agSTenpoSearch_CodeFrom   = document.frmSTenpoListSearch.txtCodeFrom.value;
		agSTenpoSearch_CodeTo     = document.frmSTenpoListSearch.txtCodeTo.value;
		agSTenpoSearch_Name       = document.frmSTenpoListSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idSKigyoSelector").size() != 0) { xSelKigyoCd = $("#idSKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idSTenpoSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/s_tenpo/S_TenpoSearch_ajax.asp"
		 , {  Mode          : agSTenpoSearch_Mode
		    , LogonShiireCd	: agSTenpoSearch_LogonShiireCd
		    , LogonEigyoCd  : agSTenpoSearch_LogonEigyoCd
		    , CodeFrom      : agSTenpoSearch_CodeFrom
		    , CodeTo        : agSTenpoSearch_CodeTo
		    , Name          : cfSTenpoSearch_EscapeSJIS(agSTenpoSearch_Name)
		    , DispMaxCnt    : agSTenpoSearch_DispMaxCnt
		    , KensakuHoukou	: xHoukou
		    , StartNum      : xStartNum
		    , SelKigyoCd		: xSelKigyoCd
		    , SelectedVal   : $("#idSTenpoSelector").val() + ""
		   }
         , function(text, status) {cfExecuteSTenpoSearch_CallBack(text, status);}
        );
}
// 店舗検索処理(コールバック)
function cfExecuteSTenpoSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idSTenpoSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 企業選択時処理
function cfOnClickSelectedSTenpoLink(xIndex) {
	$("#idSTenpoSelector").val(xIndex);
	$("#idSTenpoSelector").trigger("change");
	cfClosePopup();
}

function cfSTenpoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmSTenpoListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmSTenpoListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmSTenpoListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmSTenpoListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmSTenpoListSearch.txtCodeFrom","document.frmSTenpoListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmSTenpoListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
