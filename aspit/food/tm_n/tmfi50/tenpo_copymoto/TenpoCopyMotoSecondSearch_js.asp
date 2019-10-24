<!-- Rev 12.11.7 TenpoCopyMotoSecondSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoCopyMotoSecondSearch_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理(２重目の複写元用)
'*  備考			: 
'*  更新履歴		: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>

<%
Sub csIncludeTenpoCopyMotoSecondSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeTenpoCopyMotoSecondSearchHeader()
'*  機能概要	: 店舗検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 by 井上
'************************************************************************
%>
<script type="text/javascript" src="tenpo_copymoto/TenpoCopyMotoSecondSearch.js"></script>
<script type="text/javascript">
<!--

var agTenpoSearch_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agTenpoSearch_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agTenpoSearch_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agTenpoSearch_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agTenpoSearch_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agTenpoSearch_LayerTop     = ""            // 店舗検索レイヤーのTOP位置
var agTenpoSearch_LayerLeft    = ""            // 店舗検索レイヤーのLEFT位置

var agTenpoSearch_TenpoTankaFlg= "";		   // 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agTenpoSearch_DispMaxCnt;
var agTenpoSearch_CodeFrom;
var agTenpoSearch_CodeTo;
var agTenpoSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".TenpoCopyMotoSecondSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agTenpoSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agTenpoSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agTenpoSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agTenpoSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agTenpoSearch_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSearch_TenpoCopyMotoSecond_LayerTop").size()      != 0) {agTenpoSearch_LayerTop     = $("#idSearch_TenpoCopyMotoSecond_LayerTop").val();}
		if ($("#idSearch_TenpoCopyMotoSecond_LayerLeft").size()     != 0) {agTenpoSearch_LayerLeft    = $("#idSearch_TenpoCopyMotoSecond_LayerLeft").val();}

		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agTenpoSearch_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
    }
    
    // 店舗検索ボタン押下時処理
    $(".TenpoCopyMotoSecondSearchAreaOpener").click(function(){
		cfInitializeTenpoCopyMotoSearchArea();
		// 店舗検索レイヤーを表示
		if ((agTenpoSearch_LayerTop != "") && (agTenpoSearch_LayerLeft != "")) {
			cfOpenPopupSecond("idTenpoCopyMotoSecondSearchArea", agTenpoSearch_LayerTop, agTenpoSearch_LayerLeft);
		} else if (agTenpoSearch_LayerTop != "") {
			cfOpenPopupSecond("idTenpoCopyMotoSecondSearchArea", agTenpoSearch_LayerTop);
		} else if (agTenpoSearch_LayerLeft != "") {
			cfOpenPopupSecond("idTenpoCopyMotoSecondSearchArea", undefined, agTenpoSearch_LayerLeft);
		} else {
			cfOpenPopupSecond("idTenpoCopyMotoSecondSearchArea");
		}
    })
	
})

// 店舗検索画面の初期化
function cfInitializeTenpoCopyMotoSearchArea() {
	document.frmTenpoListCopyMotoSecondSearch.reset();
	$("#idTenpoCopyMotoSecondSearchArea_MeisaiWrapper").html("");
}

// 店舗検索処理
function cfExecuteTenpoCopyMotoSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idTenpoCopyMotoSecondSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agTenpoSearch_DispMaxCnt = document.frmTenpoListCopyMotoSecondSearch.selDispNum.value;
		agTenpoSearch_CodeFrom   = document.frmTenpoListCopyMotoSecondSearch.txtCodeFrom.value;
		agTenpoSearch_CodeTo     = document.frmTenpoListCopyMotoSecondSearch.txtCodeTo.value;
		agTenpoSearch_Name       = document.frmTenpoListCopyMotoSecondSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxCopyMotoWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoCopyMotoSecondSearchArea_MeisaiWrapper").load
		(  "tenpo_copymoto/TenpoCopyMotoSecondSearch_ajax.asp"
		 , {  Mode				: agTenpoSearch_Mode
		    , LogonKigyoCd		: agTenpoSearch_LogonKigyoCd
		    , LogonId			: agTenpoSearch_LogonUserId
		    , KintnDay			: agTenpoSearch_KitenDay
		    , hidTenpoKbn		: agTenpoSearch_TenpoKbn
		    , CodeFrom			: agTenpoSearch_CodeFrom
		    , CodeTo			: agTenpoSearch_CodeTo
		    , Name				: cfTenpoSearch_EscapeSJIS(agTenpoSearch_Name)
		    , DispMaxCnt		: agTenpoSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idCopyMotoTenpoSelector").attr("multiple")
		    , SelectedVal		: $("#idCopyMotoTenpoSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		    , SelBunsekiGroup	: $("#selBunsekiGroup").val()

			, hidTenpoTankaFlg : agTenpoSearch_TenpoTankaFlg		    
		   }
         , function(text, status) {cfExecuteTenpoCopyMotoSearch_CallBack(text, status);}
        );
}
// 店舗検索処理(コールバック)
function cfExecuteTenpoCopyMotoSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxCopyMotoWaitGif").hide();
	if (status == "success") {
		$("#idTenpoCopyMotoSecondSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 店舗選択時処理
function cfOnClickSelectedTenpoCopyMotoLink(xIndex) {
	$("#idCopyMotoTenpoSelector").val(xIndex);
	$("#idCopyMotoTenpoSelector").trigger("change");
	cfClosePopupSecond();
}

function cfFcTenpoCopyMotoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmTenpoListCopyMotoSecondSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmTenpoListCopyMotoSecondSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmTenpoListCopyMotoSecondSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmTenpoListCopyMotoSecondSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmTenpoListCopyMotoSecondSearch.txtCodeFrom","document.frmTenpoListCopyMotoSecondSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmTenpoListCopyMotoSecondSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
