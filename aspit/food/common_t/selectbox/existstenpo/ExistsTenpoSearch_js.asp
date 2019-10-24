<!-- Rev 13.3.19 TenpoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: ※注意※
'*  　　			: 　修正・追加があれば、common_t/selectbox/tenpo_second 内の
'*  　　			: 　ファイルも修正・追加すること！
'*  　　			: 　tenpo_second は二重目のﾚｲﾔｰなだけで、処理は同じ！
'*  更新履歴		: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>

<%
Sub csIncludeExistsTenpoSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeExistsTenpoSearchHeader()
'*  機能概要	: 店舗検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/existstenpo/ExistsTenpo.js"></script>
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
var agTenpoSearch_HideIdName    = "";          // レイヤー表示時に非表示にするｵﾌﾞｼﾞｪｸﾄID名(Android 2.x系のみ非表示になる)
var agTenpoSearch_ExistsTable   = "";		   // exists条件テーブル
var agExistsTenpoSelect_ExistsJoinSu       = "1";     // exists条件join数(1：企業CD、2:企業CD,店舗CD)

var agTenpoSearch_DispMaxCnt;
var agTenpoSearch_CodeFrom;
var agTenpoSearch_CodeTo;
var agTenpoSearch_Name;

$(function(){
	
	// 指定値を取得
	if ($(".TenpoSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agTenpoSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agTenpoSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agTenpoSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agTenpoSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agTenpoSearch_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSearch_Tenpo_LayerTop").size()      != 0) {agTenpoSearch_LayerTop     = $("#idSearch_Tenpo_LayerTop").val();}
		if ($("#idSearch_Tenpo_LayerLeft").size()     != 0) {agTenpoSearch_LayerLeft    = $("#idSearch_Tenpo_LayerLeft").val();}
		if ($("#idSelect_Common_TenpoTankaFlg").size() != 0) {agTenpoSearch_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
		if ($("#idSelect_Tenpo_HideIdName").size()     != 0) {agTenpoSearch_HideIdName   = $("#idSelect_Tenpo_HideIdName").val();}
		if ($("#idSelect_Common_ExistsTable").size() != 0) {agTenpoSearch_ExistsTable = $("#idSelect_Common_ExistsTable").val();}
		if ($("#idSelect_Common_ExistsTenpoJoinSu").size() != 0) {agExistsTenpoSelect_ExistsJoinSu = $("#idSelect_Common_ExistsTenpoJoinSu").val();}
    }
    
    // 店舗検索ボタン押下時処理
    $(".TenpoSearchAreaOpener").click(function(){
		cfInitializeTenpoSearchArea();
		// レイヤー表示の初期処理
		agOpenPopupHideIdName = agTenpoSearch_HideIdName;
		// 店舗検索レイヤーを表示
		if ((agTenpoSearch_LayerTop != "") && (agTenpoSearch_LayerLeft != "")) {
			cfOpenPopup("idTenpoSearchArea", agTenpoSearch_LayerTop, agTenpoSearch_LayerLeft);
		} else if (agTenpoSearch_LayerTop != "") {
			cfOpenPopup("idTenpoSearchArea", agTenpoSearch_LayerTop);
		} else if (agTenpoSearch_LayerLeft != "") {
			cfOpenPopup("idTenpoSearchArea", undefined, agTenpoSearch_LayerLeft);
		} else {
			cfOpenPopup("idTenpoSearchArea");
		}
    })
	
})

// 店舗検索画面の初期化
function cfInitializeTenpoSearchArea() {
	document.frmTenpoListSearch.reset();
	$("#idTenpoSearchArea_MeisaiWrapper").html("");
}

// 店舗検索処理
function cfExecuteTenpoSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idTenpoSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agTenpoSearch_DispMaxCnt = document.frmTenpoListSearch.selDispNum.value;
		agTenpoSearch_CodeFrom   = document.frmTenpoListSearch.txtCodeFrom.value;
		agTenpoSearch_CodeTo     = document.frmTenpoListSearch.txtCodeTo.value;
		agTenpoSearch_Name       = document.frmTenpoListSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idExistsKigyoSelector").size() != 0) { xSelKigyoCd = $("#idExistsKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/existstenpo/ExistsTenpoSearch_ajax.asp"
		 , {  Mode				: agTenpoSearch_Mode
		    , LogonKigyoCd		: agTenpoSearch_LogonKigyoCd
		    , LogonId			: agTenpoSearch_LogonUserId
		    , KintnDay			: agTenpoSearch_KitenDay
		    , hidTenpoKbn		: agTenpoSearch_TenpoKbn
		    , CodeFrom			: agTenpoSearch_CodeFrom
		    , CodeTo			: agTenpoSearch_CodeTo
		    , Name				: cfExistsTenpoSearch_EscapeSJIS(agTenpoSearch_Name)
		    , DispMaxCnt		: agTenpoSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idTenpoSelector").attr("multiple")
		    , SelectedVal		: $("#idTenpoSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		    , SelBunsekiGroup	: $("#selBunsekiGroup").val()
			, hidTenpoTankaFlg : agTenpoSearch_TenpoTankaFlg		
		    , ExistsTable       : cfExistsTenpoSearch_EscapeSJIS(agTenpoSearch_ExistsTable) + ""	
		    , ExistsJoinSu   : agExistsTenpoSelect_ExistsJoinSu	    
		   }
         , function(text, status) {cfExecuteTenpoSearch_CallBack(text, status);}
        );
}
// 店舗検索処理(コールバック)
function cfExecuteTenpoSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idTenpoSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}



// 店舗選択時処理
function cfOnClickSelectedTenpoLink(xIndex) {
	$("#idExistsTenpoSelector").val(xIndex);
	$("#idExistsTenpoSelector").trigger("change");
	cfClosePopup();
}

// 店舗複数選択のチェックボックス押下時処理
function cfOnChangeTenpoMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		$("#idTenpoSelectoeOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idTenpoSelectoeOption_0").removeAttr("selected");
	} else {
		$("#idTenpoSelectoeOption_" + xObj.value).removeAttr("selected");
		// 選択店舗が存在しない場合は"選択無し"を選択する
		if ($("#idTenpoSelector").val() == null) {
			$("#idTenpoSelectoeOption_0").attr("selected", "selected");
		}
	}
}

// 店舗複数選択のチェックボックスボタンを全選択する
function cfTenpoMultiSelectCheckBox_AllCheck() {
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeTenpoMultiSelectCheckBox($(this)[0]);
	});
}

// 店舗複数選択のチェックボックスボタンを全選択解除する
function cfTenpoMultiSelectCheckBox_AllCheckOff() {
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").each(function(){
		cfOnChangeTenpoMultiSelectCheckBox($(this)[0]);
	});
}

function cfFcTenpoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmTenpoListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmTenpoListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmTenpoListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmTenpoListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmTenpoListSearch.txtCodeFrom","document.frmTenpoListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmTenpoListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
