<!-- KamokuSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名	: KamokuSelect_js.asp
'*  機能概要		: 科目セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Sub asIncludeKamokuSelectHeader()
'************************************************************************
'*  関数名			: Sub asIncludeKamokuSelectHeader()
'*  機能概要		: 科目セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数			: 無し
'*  備考			: 
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var apKamokuSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var apKamokuSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var apKamokuSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var apKamokuSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var apKamokuSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var apKamokuSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var apKamokuSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var apKamokuSelect_FormId       = "";           // 所属フォーム名

var apKamokuSelect_CoupledFlag  = false;        // 連動フラグ
var apKamokuSelect_InitFlag     = true;         // 初期表示フラグ
var apKamokuSelect_DisabledFlag = false;        // 不活性フラグ
var apKamokuSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idKamokuSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {apKamokuSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {apKamokuSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {apKamokuSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {apKamokuSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {apKamokuSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {apKamokuSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Kamoku_InitValue").size()     != 0) {apKamokuSelect_InitValue    = $("#idSelect_Kamoku_InitValue").val();}
		if ($("#idSelect_Kamoku_FlagNoSelect").size()  != 0) {apKamokuSelect_FlagNoSelect = $("#idSelect_Kamoku_FlagNoSelect").val();}
	}
	
	// 親セレクトボックスとの連動を設定
	if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		apKamokuSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    afLoadKamokuSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		afLoadKamokuSelect();
	}
	
	// 所属フォームリセット時処理
	if (apKamokuSelect_FormId != "") {
		if (apKamokuSelect_CoupledFlag == true) {
			$("#" + apKamokuSelect_FormId).bind("reset", function() {
				apKamokuSelect_InitFlag = true
			})
		} else {
			$("#" + apKamokuSelect_FormId).bind("reset", function() {
				apKamokuSelect_InitFlag = true
				afLoadKamokuSelect();
			})
		}
	}
	
})

// 科目セレクトの再読込み
function afLoadKamokuSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idKamokuSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (apKamokuSelect_LoadFlag == true) { return; }
	apKamokuSelect_LoadFlag = true;
	
	// 科目セレクト無効化
	apKamokuSelect_DisabledFlag = $("#idKamokuSelector").attr("disabled");
	$("#idKamokuSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (apKamokuSelect_InitFlag == true) { xInitVal = apKamokuSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idKamokuSelector").load
		(  "../tsf260/kamoku/KamokuSelect_ajax.asp"
		 , {  hidMode         : apKamokuSelect_Mode
		    , hidLogonKigyoCd : apKamokuSelect_LogonKigyoCd
		    , hidLogonId      : apKamokuSelect_LogonUserId
		    , hidKintnDay     : apKamokuSelect_KitenDay
		    , hidTenpoKbn     : apKamokuSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : apKamokuSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {afLoadKamokuSelect_CallBack(text, status);}
        );
}
// 科目セレクトの再読込み(コールバック)
function afLoadKamokuSelect_CallBack(text, status) {
	if (status == "success") {
		// 科目セレクト無効化解除
		if (apKamokuSelect_DisabledFlag == false) {
			$("#idKamokuSelector").removeAttr("disabled");
		}
		// 科目セレクト変更イベント
		$("#idKamokuSelector").trigger("change");
		// 初期表示フラグを下ろす
		apKamokuSelect_InitFlag = false;
	}
	apKamokuSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
