<!-- Rev 11.6.20 MenuBumonSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: MenuBumonSelect_js.asp
'*  機能概要		: メニュー部門セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Sub csIncludeMenuBumonSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeMenuBumonSelectHeader()
'*  機能概要	: メニュー部門セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agMenuBumonSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agMenuBumonSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agMenuBumonSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agMenuBumonSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agMenuBumonSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agMenuBumonSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agMenuBumonSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agMenuBumonSelect_FormId       = "";           // 所属フォーム名

var agMenuBumonSelect_CoupledFlag  = false;        // 連動フラグ
var agMenuBumonSelect_InitFlag     = true;         // 初期表示フラグ
var agMenuBumonSelect_DisabledFlag = false;        // 不活性フラグ


$(function(){

	// 指定値を取得
	if ($("#idMenuBumonSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()            != 0) {agMenuBumonSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size()    != 0) {agMenuBumonSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()     != 0) {agMenuBumonSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()        != 0) {agMenuBumonSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()      != 0) {agMenuBumonSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()          != 0) {agMenuBumonSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_MenuBumon_InitValue").size()    != 0) {agMenuBumonSelect_InitValue    = $("#idSelect_MenuBumon_InitValue").val();}
		if ($("#idSelect_MenuBumon_FlagNoSelect").size() != 0) {agMenuBumonSelect_FlagNoSelect = $("#idSelect_MenuBumon_FlagNoSelect").val();}
    }
	
	// 親セレクトボックスとの連動を設定
	if (cfIsSingleSelectBox("idMenuGroupSelector") == true) {
		// メニューグループ選択(シングルセレクト)が存在する場合 ⇒ メニューグループ選択に連動
		agMenuBumonSelect_CoupledFlag = true;
		$("#idMenuGroupSelector").change(function(){
		    cfLoadMenuBumonSelect();
		})
    } else if (cfIsSingleSelectBox("idGyotaiSelector") == true) {
		// 業態選択(シングルセレクト)が存在する場合 ⇒ 業態選択に連動
		agMenuBumonSelect_CoupledFlag = true;
		$("#idGyotaiSelector").change(function(){
		    cfLoadMenuBumonSelect();
		})
    } else if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agMenuBumonSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadMenuBumonSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadMenuBumonSelect();
	}
	
	// 所属フォームリセット時処理
	if (agMenuBumonSelect_CoupledFlag == true) {
		$("#" + agMenuBumonSelect_FormId).bind("reset", function() {
			agMenuBumonSelect_InitFlag = true
		})
	} else {
		$("#" + agMenuBumonSelect_FormId).bind("reset", function() {
			agMenuBumonSelect_InitFlag = true
			cfLoadMenuBumonSelect();
		})
	}
    
})

// メニューグループセレクトの再読込み
function cfLoadMenuBumonSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idMenuBumonSelector") == false) { return; }
	
	// メニューグループセレクト無効化
	agMenuBumonSelect_DisabledFlag = $("#idMenuBumonSelector").attr("disabled");
	$("#idMenuBumonSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 選択業態CD取得
	var xSelGyotaiCd = "0";
	if (($("#idGyotaiSelector").size() != 0) && (cfIsMultchSelectBox("idGyotaiSelector") == false)) {
		xSelGyotaiCd = $("#idGyotaiSelector").val();
	}
	
	// 選択ﾒﾆｭｰｸﾞﾙｰﾌﾟCD取得
	var xSelMenuGroupCd = "0";
	if (($("#idMenuGroupSelector").size() != 0) && (cfIsMultchSelectBox("idMenuGroupSelector") == false)) {
		xSelGyotaiCd = $("#idMenuGroupSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agMenuBumonSelect_InitFlag == true) { xInitVal = agMenuBumonSelect_InitValue; }

	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idMenuBumonSelector").load
		(  "../../common_t/selectbox/MenuBumon/MenuBumonSelect_ajax.asp"
		 , {  hidMode		    : agMenuBumonSelect_Mode
		    , hidLogonKigyoCd   : agMenuBumonSelect_LogonKigyoCd
		    , hidLogonId        : agMenuBumonSelect_LogonUserId
		    , hidKintnDay       : agMenuBumonSelect_KitenDay
		    , hidTenpoKbn       : agMenuBumonSelect_TenpoKbn
		    , hidInitSelected   : agMenuBumonSelect_InitValue
		    , hidFlagNoSelect   : agMenuBumonSelect_FlagNoSelect
 		    , hidSelKigyoCd     : xSelKigyoCd
 		    , hidSelGyotaiCd    : xSelGyotaiCd
 		    , hidSelMenuGroupCd : xSelMenuGroupCd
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

//-->
</script>
<%
End Sub
%>
