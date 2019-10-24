<!-- Rev 12.11.7 TenpoCopySakiSecondSearch_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoCopySakiSecondSearch_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理(２重目の複写元用)
'*  備考			: 
'*  更新履歴		: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>

<%
Sub csIncludeTenpoCopySakiSecondSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeTenpoCopySakiSecondSearchHeader()
'*  機能概要	: 店舗検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 by 井上
'************************************************************************
%>
<script type="text/javascript" src="tenpo_copySaki/TenpoCopySakiSecondSearch.js"></script>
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

var agTenpoSearch_CopyMotoSettingMode = "0"
var agTenpoSearch_CopyMotoSelTenpo = "0"

$(function(){
	
	// 指定値を取得
	if ($(".TenpoCopySakiSecondSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agTenpoSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agTenpoSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agTenpoSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agTenpoSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agTenpoSearch_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSearch_TenpoCopySakiSecond_LayerTop").size()      != 0) {agTenpoSearch_LayerTop     = $("#idSearch_TenpoCopySakiSecond_LayerTop").val();}
		if ($("#idSearch_TenpoCopySakiSecond_LayerLeft").size()     != 0) {agTenpoSearch_LayerLeft    = $("#idSearch_TenpoCopySakiSecond_LayerLeft").val();}

		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agTenpoSearch_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}

		if ($("input[name=rdoCopyMotoSettingMode]:checked").size()	!= 0) {agTenpoSearch_CopyMotoSettingMode= $("input[name=rdoCopyMotoSettingMode]:checked").val();}
		if ($("#idCopyMotoTenpoSelector").size()	!= 0)                 {agTenpoSearch_CopyMotoSelTenpo= $("#idCopyMotoTenpoSelector").val();}
    }
    
    // 店舗検索ボタン押下時処理
    $(".TenpoCopySakiSecondSearchAreaOpener").click(function(){
		cfInitializeTenpoCopySakiSearchArea();
		// 店舗検索レイヤーを表示
		if ((agTenpoSearch_LayerTop != "") && (agTenpoSearch_LayerLeft != "")) {
			cfOpenPopupSecond("idTenpoCopySakiSecondSearchArea", agTenpoSearch_LayerTop, agTenpoSearch_LayerLeft);
		} else if (agTenpoSearch_LayerTop != "") {
			cfOpenPopupSecond("idTenpoCopySakiSecondSearchArea", agTenpoSearch_LayerTop);
		} else if (agTenpoSearch_LayerLeft != "") {
			cfOpenPopupSecond("idTenpoCopySakiSecondSearchArea", undefined, agTenpoSearch_LayerLeft);
		} else {
			cfOpenPopupSecond("idTenpoCopySakiSecondSearchArea");
		}
    })
	
})

// 店舗検索画面の初期化
function cfInitializeTenpoCopySakiSearchArea() {
	document.frmTenpoListCopySakiSecondSearch.reset();
	$("#idTenpoCopySakiSecondSearchArea_MeisaiWrapper").html("");
}

// 店舗検索処理
function cfExecuteTenpoCopySakiSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idTenpoCopySakiSecondSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agTenpoSearch_DispMaxCnt = document.frmTenpoListCopySakiSecondSearch.selDispNum.value;
		agTenpoSearch_CodeFrom   = document.frmTenpoListCopySakiSecondSearch.txtCodeFrom.value;
		agTenpoSearch_CodeTo     = document.frmTenpoListCopySakiSecondSearch.txtCodeTo.value;
		agTenpoSearch_Name       = document.frmTenpoListCopySakiSecondSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxCopySakiWaitGif").show();
    
	// 選択設定単位取得
	var agTenpoSearch_CopyMotoSettingMode = $("input[name=rdoCopyMotoSettingMode]:checked").val();
	
	// 選択店舗CD取得
	if ($("#idCopyMotoTenpoSelector").size() != 0) {
		if ($("#idCopyMotoTenpoSelector").val() != null) {
			agTenpoSearch_CopyMotoSelTenpo = $("#idCopyMotoTenpoSelector").val();
		}
	}
    
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoCopySakiSecondSearchArea_MeisaiWrapper").load
		(  "tenpo_copySaki/TenpoCopySakiSecondSearch_ajax.asp"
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
		    , FlagMultiple		: $("#idCopySakiTenpoSelector").attr("multiple")
		    , SelectedVal		: $("#idCopySakiTenpoSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		    , SelBunsekiGroup	: $("#selBunsekiGroup").val()

			, hidTenpoTankaFlg : agTenpoSearch_TenpoTankaFlg		
			
			, hidCopyMotoSettingMode : agTenpoSearch_CopyMotoSettingMode
			, hidCopyMotoSelTenpo    : agTenpoSearch_CopyMotoSelTenpo
		   }
         , function(text, status) {cfExecuteTenpoCopySakiSearch_CallBack(text, status);}
        );
}
// 店舗検索処理(コールバック)
function cfExecuteTenpoCopySakiSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxCopySakiWaitGif").hide();
	if (status == "success") {
		$("#idTenpoCopySakiSecondSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 店舗選択時処理
function cfOnClickSelectedTenpoCopySakiLink(xIndex) {
	$("#idCopySakiTenpoSelector").val(xIndex);
	$("#idCopySakiTenpoSelector").trigger("change");
	cfClosePopupSecond();
}

// 店舗複数選択のチェックボックス押下時処理
function cfOnChangeTenpoCopySakiMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idCopySakiTenpoSelectoeOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idCopySakiTenpoSelectoeOption_0").removeAttr("selected");
	} else {
		$("#idCopySakiTenpoSelectoeOption_" + xObj.value).removeAttr("selected");
		// 選択店舗が存在しない場合は"選択無し"を選択する
		if ($("#idCopySakiTenpoSelector").val() == null) {
			$("#idCopySakiTenpoSelectoeOption_0").attr("selected", "selected");
		}
	}
}

// 店舗複数選択のチェックボックスボタンを全選択する
function cfTenpoCopySakiMultiSelectCheckBox_AllCheck() {
	$("#idTenpoCopySakiSecondSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idTenpoCopySakiSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeTenpoCopySakiMultiSelectCheckBox($(this)[0]);
	});
}

// 店舗複数選択のチェックボックスボタンを全選択解除する
function cfTenpoCopySakiMultiSelectCheckBox_AllCheckOff() {
	$("#idTenpoCopySakiSecondSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idTenpoCopySakiSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeTenpoCopySakiMultiSelectCheckBox($(this)[0]);
	});
}

// クリアボタン押下時
function cfTenpoCopySakiMultiSelectCheckBox_Clear() {
	document.frmTenpoListCopySakiSecondSearch.reset();
	document.frmTenpoListCopySakiSecondSearchMeisai.reset();
	$("#idTenpoCopySakiSecondSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeTenpoCopySakiMultiSelectCheckBox($(this)[0]);
	});
}


function cfFcTenpoCopySakiSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmTenpoListCopySakiSecondSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmTenpoListCopySakiSecondSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmTenpoListCopySakiSecondSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmTenpoListCopySakiSecondSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmTenpoListCopySakiSecondSearch.txtCodeFrom","document.frmTenpoListCopySakiSecondSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmTenpoListCopySakiSecondSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
