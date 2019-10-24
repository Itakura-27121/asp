<!-- DaiChuBunruiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名	: DaiChuBunruiSelect_js.asp
'*  機能概要		: 食材分類セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Sub asIncludeDaiChuBunruiSelectHeader()
'************************************************************************
'*  関数名			: Sub asIncludeDaiChuBunruiSelectHeader()
'*  機能概要		: 食材分類セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数			: 無し
'*  備考			: 
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var apDaiChuBunruiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var apDaiChuBunruiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var apDaiChuBunruiSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var apDaiChuBunruiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var apDaiChuBunruiSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var apDaiChuBunruiSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var apDaiChuBunruiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var apDaiChuBunruiSelect_FormId       = "";           // 所属フォーム名

var apDaiChuBunruiSelect_CoupledFlag  = false;        // 連動フラグ
var apDaiChuBunruiSelect_InitFlag     = true;         // 初期表示フラグ
var apDaiChuBunruiSelect_DisabledFlag = false;        // 不活性フラグ
var apDaiChuBunruiSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idDaiChuBunruiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {apDaiChuBunruiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {apDaiChuBunruiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {apDaiChuBunruiSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {apDaiChuBunruiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {apDaiChuBunruiSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {apDaiChuBunruiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_DaiChuBunrui_InitValue").size()     != 0) {apDaiChuBunruiSelect_InitValue    = $("#idSelect_DaiChuBunrui_InitValue").val();}
		if ($("#idSelect_DaiChuBunrui_FlagNoSelect").size()  != 0) {apDaiChuBunruiSelect_FlagNoSelect = $("#idSelect_DaiChuBunrui_FlagNoSelect").val();}
	}
	
	// 親セレクトボックスとの連動を設定
	if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		apDaiChuBunruiSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    afLoadDaiChuBunruiSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		afLoadDaiChuBunruiSelect();
	}
	
	// 所属フォームリセット時処理
	if (apDaiChuBunruiSelect_FormId != "") {
		if (apDaiChuBunruiSelect_CoupledFlag == true) {
			$("#" + apDaiChuBunruiSelect_FormId).bind("reset", function() {
				apDaiChuBunruiSelect_InitFlag = true
			})
		} else {
			$("#" + apDaiChuBunruiSelect_FormId).bind("reset", function() {
				apDaiChuBunruiSelect_InitFlag = true
				afLoadDaiChuBunruiSelect();
			})
		}
	}
	
})

// 食材分類セレクトの再読込み
function afLoadDaiChuBunruiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idDaiChuBunruiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (apDaiChuBunruiSelect_LoadFlag == true) { return; }
	apDaiChuBunruiSelect_LoadFlag = true;
	
	// 食材分類セレクト無効化
	apDaiChuBunruiSelect_DisabledFlag = $("#idDaiChuBunruiSelector").attr("disabled");
	$("#idDaiChuBunruiSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (apDaiChuBunruiSelect_InitFlag == true) { xInitVal = apDaiChuBunruiSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idDaiChuBunruiSelector").load
		(  "../tsf260/daichubunrui/DaiChuBunruiSelect_ajax.asp"
		 , {  hidMode         : apDaiChuBunruiSelect_Mode
		    , hidLogonKigyoCd : apDaiChuBunruiSelect_LogonKigyoCd
		    , hidLogonId      : apDaiChuBunruiSelect_LogonUserId
		    , hidKintnDay     : apDaiChuBunruiSelect_KitenDay
		    , hidTenpoKbn     : apDaiChuBunruiSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : apDaiChuBunruiSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {afLoadDaiChuBunruiSelect_CallBack(text, status);}
        );
}
// 食材分類セレクトの再読込み(コールバック)
function afLoadDaiChuBunruiSelect_CallBack(text, status) {
	if (status == "success") {
		// 食材分類セレクト無効化解除
		if (apDaiChuBunruiSelect_DisabledFlag == false) {
			$("#idDaiChuBunruiSelector").removeAttr("disabled");
		}
		// 食材分類セレクト変更イベント
		$("#idDaiChuBunruiSelector").trigger("change");
		// 初期表示フラグを下ろす
		apDaiChuBunruiSelect_InitFlag = false;
	}
	apDaiChuBunruiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
