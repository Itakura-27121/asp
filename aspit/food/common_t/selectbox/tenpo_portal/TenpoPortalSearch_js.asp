<!-- Rev 11.6.20 TenpoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'*                  : Rev 13.1.16 ｾｯｼｮﾝﾁｪｯｸ関数を追加 By 井上
'************************************************************************
%>

<%
Sub csIncludeTenpoPortalSearchHeader()
'************************************************************************
'*  関数名		: Sub csIncludeTenpoPortalSearchHeader()
'*  機能概要	: ポータル向け店舗検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/tenpo_portal/TenpoPortalSearch.js"></script>
<script type="text/javascript">
<!--

var agTenpoPortalSearch_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agTenpoPortalSearch_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agTenpoPortalSearch_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agTenpoPortalSearch_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agTenpoPortalSearch_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agTenpoPortalSearch_LayerTop     = ""            // 店舗検索レイヤーのTOP位置
var agTenpoPortalSearch_LayerLeft    = ""            // 店舗検索レイヤーのLEFT位置

var agTenpoPortalSearch_DispMaxCnt;
var agTenpoPortalSearch_CodeFrom;
var agTenpoPortalSearch_CodeTo;
var agTenpoPortalSearch_Name;

$(function(){
	// 指定値を取得
	if ($(".TenpoPortalSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agTenpoPortalSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agTenpoPortalSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agTenpoPortalSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agTenpoPortalSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agTenpoPortalSearch_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSearch_TenpoPortal_LayerTop").size()      != 0) {agTenpoPortalSearch_LayerTop     = $("#idSearch_TenpoPortal_LayerTop").val();}
		if ($("#idSearch_TenpoPortal_LayerLeft").size()     != 0) {agTenpoPortalSearch_LayerLeft    = $("#idSearch_TenpoPortal_LayerLeft").val();}
    }
    
    // 店舗検索ボタン押下時処理
    $(".TenpoPortalSearchAreaOpener").click(function(){
		cfInitializeTenpoPortalSearchArea();
		// 店舗検索レイヤーを表示
		if ((agTenpoPortalSearch_LayerTop != "") && (agTenpoPortalSearch_LayerLeft != "")) {
			cfOpenPopup("idTenpoPortalSearchArea", agTenpoPortalSearch_LayerTop, agTenpoPortalSearch_LayerLeft);
		} else if (agTenpoPortalSearch_LayerTop != "") {
			cfOpenPopup("idTenpoPortalSearchArea", agTenpoPortalSearch_LayerTop);
		} else if (agTenpoPortalSearch_LayerLeft != "") {
			cfOpenPopup("idTenpoPortalSearchArea", undefined, agTenpoPortalSearch_LayerLeft);
		} else {
			cfOpenPopup("idTenpoPortalSearchArea");
		}
    })
	
})

// 店舗検索画面の初期化
function cfInitializeTenpoPortalSearchArea() {
	document.frmTenpoPortalListSearch.reset();
	$("#idTenpoPortalSearchArea_MeisaiWrapper").html("");
}

// 店舗検索処理
function cfExecuteTenpoPortalSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idTenpoPortalSearchArea image").attr("disabled", "disabled");
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		// 初回検索時
		agTenpoPortalSearch_DispMaxCnt = document.frmTenpoPortalListSearch.selDispNum.value;
		agTenpoPortalSearch_CodeFrom   = document.frmTenpoPortalListSearch.txtCodeFrom.value;
		agTenpoPortalSearch_CodeTo     = document.frmTenpoPortalListSearch.txtCodeTo.value;
		agTenpoPortalSearch_Name       = document.frmTenpoPortalListSearch.txtName.value;
	}
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	// 待ち画像表示
    $("#idAjaxWaitGif").show();
    // 選択店舗CSVを作成
    var xSelectedTenpoCsv = ""
    if (xHoukou == 0) {
		// 初回時は呼び出しもとの店舗セレクトボックスから取得
		$("#idTenpoPortalSelector option").each(function(){
			if ($(this).val() == 0) {return true;}
			xSelectedTenpoCsv = xSelectedTenpoCsv + "," + $(this).val();
		});
	} else {
		// 初回以外は変数に保持した選択店舗から取得
		for (i = 0; i < agTenpoPortalSelect_TempTenpoList.length; i++) {
			if ((agTenpoPortalSelect_TempTenpoList[i] != "") && (agTenpoPortalSelect_TempTenpoList[i] != undefined)) {
				xSelectedTenpoCsv = xSelectedTenpoCsv + "," + agTenpoPortalSelect_TempTenpoList[i]
			}
		}
	}
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoPortalSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/tenpo_portal/TenpoPortalSearch_ajax.asp"
		 , {  Mode          : agTenpoPortalSearch_Mode
		    , LogonKigyoCd  : agTenpoPortalSearch_LogonKigyoCd
		    , LogonId       : agTenpoPortalSearch_LogonUserId
		    , KintnDay      : agTenpoPortalSearch_KitenDay
		    , hidTenpoKbn   : agTenpoPortalSearch_TenpoKbn
		    , CodeFrom      : agTenpoPortalSearch_CodeFrom
		    , CodeTo        : agTenpoPortalSearch_CodeTo
		    , Name          : cfTenpoPortalSearch_EscapeSJIS(agTenpoPortalSearch_Name)
		    , DispMaxCnt    : agTenpoPortalSearch_DispMaxCnt
		    , KensakuHoukou : xHoukou
		    , StartNum      : xStartNum
		    , FlagMultiple  : $("#idTenpoPortalSelector").attr("multiple")
		    , SelectedVal   : xSelectedTenpoCsv
		    , SelKigyoCd    : xSelKigyoCd
		   }
         , function(text, status) {cfExecuteTenpoPortalSearch_CallBack(text, status);}
        );
}
// 店舗検索処理(コールバック)
function cfExecuteTenpoPortalSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idTenpoPortalSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
		// 検索結果店舗一覧を取得
		if ($("#idTenpoPortalSearchArea_AllTenpoCsv").size() != 0) {
			for (i = 0; i < agTenpoPortalSelect_TempTenpoList.length; i++) {
				if (agTenpoPortalSelect_TempTenpoList[i] != "") {
					if ($("#idTenpoPortalSearchArea_AllTenpoCsv").val().indexOf("," + i + ",") == -1) {
						agTenpoPortalSelect_TempTenpoList[i] = "";
					}
				}
			}
		}
	}
}

// 店舗複数選択のチェックボックスボタンを全選択する
function cfTenpoMultiSelectCheckBox_AllCheck() {
	$("#idTenpoPortalSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idTenpoPortalSearchArea_MeisaiTable input:checkbox").change();
}

// 店舗複数選択のチェックボックスボタンを全選択解除する
function cfTenpoMultiSelectCheckBox_AllCheckOff() {
	$("#idTenpoPortalSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idTenpoPortalSearchArea_MeisaiTable input:checkbox").change();
}

// チェックボックス押下時の処理
function cfOnChangeTenpoMultiSelectCheckBox(xObj) {
	if (xObj.checked == true) {
		agTenpoPortalSelect_TempTenpoList[xObj.value] = "" + xObj.value;
	} else {
		agTenpoPortalSelect_TempTenpoList[xObj.value] = "";
	}
}

// 反映ボタン押下時処理
function cfOnClickHaneiButton() {
	var xCheckedFlag = false;
	for (i = 0; i < agTenpoPortalSelect_TempTenpoList.length; i++) {
		xCheckedFlag = (agTenpoPortalSelect_TempTenpoList[i] != "")
		if (xCheckedFlag == true) { break; }
	}
	if (xCheckedFlag == false) {
		alert("店舗を一つ以上選択して下さい。");
		return;
	}
	cfLoadTenpoPortalSelect();
}

function cfTenpoPortalSearchInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmTenpoPortalListSearch.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmTenpoPortalListSearch.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmTenpoPortalListSearch.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmTenpoPortalListSearch.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmTenpoPortalListSearch.txtCodeFrom","document.frmTenpoPortalListSearch.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmTenpoPortalListSearch.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
