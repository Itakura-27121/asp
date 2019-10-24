
var agMenuBumonSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agMenuBumonSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agMenuBumonSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agMenuBumonSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agMenuBumonSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agMenuBumonSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agMenuBumonSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)

var agMenuBumonSelect_DisabledFlag;


$(function(){

	// 指定値を取得
	if ($("#idMenuBumonSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agMenuBumonSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agMenuBumonSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agMenuBumonSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agMenuBumonSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agMenuBumonSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_MenuBumon_InitValue").size()     != 0) {agMenuBumonSelect_InitValue    = $("#idSelect_MenuBumon_InitValue").val();}
		if ($("#idSelect_MenuBumon_FlagNoSelect").size()  != 0) {agMenuBumonSelect_FlagNoSelect = $("#idSelect_MenuBumon_FlagNoSelect").val();}

    }
	
   
    // ﾒﾆｭｰｸﾞﾙｰﾌﾟセレクト変更時処理
	if ($("#idMenuGroupSelector").size() == 0) {
		cfLoadMenuBumonSelect();
	} else {
		$("#idMenuGroupSelector").change(function(){
		    cfLoadMenuBumonSelect();
		})
    }    
    
    
})

// メニューグループセレクトの再読込み
function cfLoadMenuBumonSelect() {

	// メニューグループセレクトが存在しない場合は処理を行わない
	if ($("#idMenuBumonSelector").size() == 0) { return; }
	
	// SELECTタグではない場合は処理を行わない
	if ($("#idMenuBumonSelector")[0].nodeName.toLowerCase() != "select") { return; }
	
	// メニューグループセレクト無効化
	agMenuBumonSelect_DisabledFlag = $("#idMenuBumonSelector").attr("disabled");
	$("#idMenuBumonSelector").attr("disabled", "disabled");

	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }


	// 選択企業CD取得
	var xSelMenuGroupCd = "0";
	if ($("#idMenuGroupSelector").size() != 0) { xSelMenuGroupCd = $("#idMenuGroupSelector").val(); }


	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idMenuBumonSelector").load
		(  "../../common_t/selectbox/MenuBumon/MenuBumonSelect_ajax.asp"
		 , {  hidMode		  : agMenuBumonSelect_Mode
		    , hidLogonKigyoCd : agMenuBumonSelect_LogonKigyoCd
		    , hidLogonId      : agMenuBumonSelect_LogonUserId
		    , hidKintnDay     : agMenuBumonSelect_KitenDay
		    , hidTenpoKbn     : agMenuBumonSelect_TenpoKbn
		    , hidInitSelected : agMenuBumonSelect_InitValue
		    , hidFlagNoSelect : agMenuBumonSelect_FlagNoSelect
 		    , hidSelKigyoCd   : xSelKigyoCd
 		    , hidSelGroupCd   : xSelMenuGroupCd
 			}
         , function(text, status) {cfLoadMenuBumonSelect_CallBack(text, status);}
        );
}

// メニューグループセレクトの再読込み(コールバック)
function cfLoadMenuBumonSelect_CallBack(text, status) {
	if (status == "success") {
		// メニューグループセレクト無効化解除
		if (agMenuBumonSelect_DisabledFlag == false) {
			$("#idMenuBumonSelector").removeAttr("disabled");
		}
		// メニューグループセレクト変更イベント
		$("#idMenuBumonSelector").trigger("change");
		// 初期設定値をクリア
		agMenuBumonSelect_InitValue = "";
	}
}
