<!-- Rev 11.6.20 TenpoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoPortalSelect_js.asp
'*  機能概要		: ポータル向け店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'*          	    : Rev 13.1.16 直営/FC別の表示機能追加 By 井上
'************************************************************************
%>

<%
Sub csIncludeTenpoPortalSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeTenpoPortalSelectHeader()
'*  機能概要	: ポータル向けの店舗セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'*          	: Rev 13.1.16 直営/FC別の表示機能追加 By 井上
'************************************************************************
%>
<script type="text/javascript">
<!--

var agTenpoPortalSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agTenpoPortalSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agTenpoPortalSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agTenpoPortalSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agTenpoPortalSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agTenpoPortalSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agTenpoPortalSelect_TempTenpoList_bak = "";      // 初期表示時店舗絞り込み
var agTenpoPortalSelect_PortalId     = "" ;          // システムID(1:売上)
var agTenpoPortalSelect_InitKbn      = "0";          // 初期表示時選択行判定(売上ポータル用)
var agTenpoPortalSelect_FcKigyo      = "0";          // 初期表示時選択行FC店計判定(売上ポータル用)

var agTenpoPortalSelect_LoadFlag     = false;        // ロード中フラグ
var xKigyoChangeFlg                  = false;

// 現在選択中の店舗保存の為の配列
var agTenpoPortalSelect_TempTenpoList;


$(function(){
	
	// 指定値を取得
	if ($("#idTenpoPortalSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agTenpoPortalSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agTenpoPortalSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agTenpoPortalSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agTenpoPortalSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agTenpoPortalSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Tenpo_InitValue").size()     != 0) {agTenpoPortalSelect_InitValue    = $("#idSelect_Tenpo_InitValue").val();}
		if ($("#idSelect_Common_PortalId").size()     != 0) {agTenpoPortalSelect_PortalId     = $("#idSelect_Common_PortalId").val();}
		if ($("#idSelect_Tenpo_InitKbn").size()       != 0) {agTenpoPortalSelect_InitKbn      = $("#idSelect_Tenpo_InitKbn").val();}
		if ($("#idSelect_Tenpo_FcKigyo").size()       != 0) {agTenpoPortalSelect_FcKigyo      = $("#idSelect_Tenpo_FcKigyo").val();}
		if ($("#idSelect_Tenpo_InitTenpoList").size() != 0) {agTenpoPortalSelect_TempTenpoList_bak = $("#idSelect_Tenpo_InitTenpoList").val();}
	}
	
	// 企業セレクト変更時処理
	if ($("#idKigyoSelector").size() == 0) {
		cfLoadTenpoPortalSelect();
	} else {
		$("#idKigyoSelector").change(function(){
			agTenpoPortalSelect_TempTenpoList = null;
			// 初期表示以外の場合のみ店舗リストの初期化
			if ($("#idSelect_Commom_HyojiFlg").size() != 0) {
				if ($("#idSelect_Commom_HyojiFlg").val() == 1){
					$("#idSelect_Tenpo_InitTenpoList").val("");
					agTenpoPortalSelect_TempTenpoList_bak = "";
				} else {
					$("#idSelect_Commom_HyojiFlg").val(1);
				}
			}
		    cfLoadTenpoPortalSelect();
		})
    }
    
    // 店舗セレクト設定
	agTenpoPortalSelect_TempTenpoList = null;
	
})

// 店舗セレクトの再読込み
function cfLoadTenpoPortalSelect() {
	
	// 店舗セレクトが存在しない場合は処理を行わない
	if ($("#idTenpoPortalSelector").size() == 0) { return; }
	
	// SELECTタグではない場合は処理を行わない
	if ($("#idTenpoPortalSelector")[0].nodeName.toLowerCase() != "select") { return; }
	
	// ロード中の場合処理を抜ける
	if (agTenpoPortalSelect_LoadFlag == true) { return; }
	agTenpoPortalSelect_LoadFlag = true;
	
	// 店舗セレクト無効化
	agTenpoPortalSelect_DisabledFlag = $("#idTenpoPortalSelector").attr("disabled");
	$("#idTenpoPortalSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }
	
	// 表示対象店舗インデックスのCSVを作成
	var xTenpoIndexCsv = ""
	if (agTenpoPortalSelect_TempTenpoList != null) {
		for (i = 0; i < agTenpoPortalSelect_TempTenpoList.length; i++) {
			if ((agTenpoPortalSelect_TempTenpoList[i] != "") && (agTenpoPortalSelect_TempTenpoList[i] != undefined)) {
				xTenpoIndexCsv = xTenpoIndexCsv + "," + agTenpoPortalSelect_TempTenpoList[i];
			}
		}
		xTenpoIndexCsv = xTenpoIndexCsv.substring(1);
		if ($("#idSelect_Tenpo_InitTenpoList").size() != 0){
			$("#idSelect_Tenpo_InitTenpoList").val(xTenpoIndexCsv);
		}
	} else {
		if (agTenpoPortalSelect_TempTenpoList_bak != "") {
			xTenpoIndexCsv = agTenpoPortalSelect_TempTenpoList_bak;
		}
	}

	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoPortalSelector").load
		(  "../../common_t/selectbox/tenpo_portal/TenpoPortalSelect_ajax.asp"
		 , {  hidMode          : agTenpoPortalSelect_Mode
		    , hidLogonKigyoCd  : agTenpoPortalSelect_LogonKigyoCd
		    , hidLogonId       : agTenpoPortalSelect_LogonUserId
		    , hidKintnDay      : agTenpoPortalSelect_KitenDay
		    , hidTenpoKbn      : agTenpoPortalSelect_TenpoKbn
		    , hidInitSelected  : agTenpoPortalSelect_InitValue
		    , hidTenpoIndexCsv : xTenpoIndexCsv
		    , hidSelKigyoCd    : xSelKigyoCd
		    , hidPortalId      : agTenpoPortalSelect_PortalId
		    , hidTenpoInitKbn  : agTenpoPortalSelect_InitKbn
		    , hidFcKigyo       : agTenpoPortalSelect_FcKigyo
           }
         , function(text, status) {cfLoadTenpoPortalSelect_CallBack(text, status);}
        );
}
// 店舗セレクトの再読込み(コールバック)
function cfLoadTenpoPortalSelect_CallBack(text, status) {
	if (status == "success") {
		// 選択店舗配列未作成の場合は作成
		if (agTenpoPortalSelect_TempTenpoList == null) {
			// 配列未作成の場合は作成
			agTenpoPortalSelect_TempTenpoList = new Array();
			// 店舗セレクトの中身を配列に保存
			cfSaveTenpoPortalSelectOptionsToTempArray()
		}
		// 店舗セレクト無効化解除
		if (agTenpoPortalSelect_DisabledFlag == false) {
			$("#idTenpoPortalSelector").removeAttr("disabled");
		}
		// 店舗セレクト変更イベント
		$("#idTenpoPortalSelector").trigger("change");
		// 初期設定値をクリア
		agTenpoPortalSelect_InitValue = "";
		// ポップアップクローズ
		cfClosePopup();
	}
	agTenpoPortalSelect_LoadFlag = false;
}

// 店舗セレクトの中身を配列に保存
function cfSaveTenpoPortalSelectOptionsToTempArray() {
	$("#idTenpoPortalSelector option").each(function(){
		if ($(this).val() == 0) {return true;}
		agTenpoPortalSelect_TempTenpoList[$(this).val()] = $(this).val();
	});
}

//-->
</script>
<%
End Sub
%>
