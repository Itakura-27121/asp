<!-- BumonSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名	: BumonSelect_js.asp
'*  機能概要		: 部門セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Sub asIncludeBumonSelectHeader()
'************************************************************************
'*  関数名			: Sub asIncludeBumonSelectHeader()
'*  機能概要		: 部門セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数			: 無し
'*  備考			: 
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript" src="../../ts/tsf260/bumon/BumonSelect.js"></script>
<script type="text/javascript">
<!--

var apBumonSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var apBumonSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var apBumonSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var apBumonSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var apBumonSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var apBumonSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var apBumonSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var apBumonSelect_FormId       = "";           // 所属フォーム名

var apBumonSelect_CoupledFlag  = false;        // 連動フラグ
var apBumonSelect_InitFlag     = true;         // 初期表示フラグ
var apBumonSelect_DisabledFlag = false;        // 不活性フラグ
var apBumonSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idBumonSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {apBumonSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {apBumonSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {apBumonSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {apBumonSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {apBumonSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {apBumonSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Bumon_InitValue").size()     != 0) {apBumonSelect_InitValue    = $("#idSelect_Bumon_InitValue").val();}
		if ($("#idSelect_Bumon_FlagNoSelect").size()  != 0) {apBumonSelect_FlagNoSelect = $("#idSelect_Bumon_FlagNoSelect").val();}
	}
	
	// 親セレクトボックスとの連動を設定
	if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		apBumonSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    afLoadBumonSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		afLoadBumonSelect();
	}
	
	// 所属フォームリセット時処理
	if (apBumonSelect_FormId != "") {
		if (apBumonSelect_CoupledFlag == true) {
			$("#" + apBumonSelect_FormId).bind("reset", function() {
				apBumonSelect_InitFlag = true
			})
		} else {
			$("#" + apBumonSelect_FormId).bind("reset", function() {
				apBumonSelect_InitFlag = true
				afLoadBumonSelect();
			})
		}
	}
})

// 部門セレクトの再読込み
function afLoadBumonSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idBumonSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (apBumonSelect_LoadFlag == true) { return; }
	apBumonSelect_LoadFlag = true;
	
	// 部門セレクト無効化
	apBumonSelect_DisabledFlag = $("#idBumonSelector").attr("disabled");
	$("#idBumonSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (apBumonSelect_InitFlag == true) { xInitVal = apBumonSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idBumonSelector").load
		(  "../tsf260/bumon/BumonSelect_ajax.asp"
		 , {  hidMode         : apBumonSelect_Mode
		    , hidLogonKigyoCd : apBumonSelect_LogonKigyoCd
		    , hidLogonId      : apBumonSelect_LogonUserId
		    , hidKintnDay     : apBumonSelect_KitenDay
		    , hidTenpoKbn     : apBumonSelect_TenpoKbn
		    , hidInitSelected : afBumonSelect_EscapeSJIS(xInitVal)
		    , hidFlagNoSelect : apBumonSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {afLoadBumonSelect_CallBack(text, status);}
        );
}
// 部門セレクトの再読込み(コールバック)
function afLoadBumonSelect_CallBack(text, status) {
	if (status == "success") {
		// 部門セレクト無効化解除
		if (apBumonSelect_DisabledFlag == false) {
			$("#idBumonSelector").removeAttr("disabled");
		}
		// 部門セレクト変更イベント
		$("#idBumonSelector").trigger("change");
		// 初期表示フラグを下ろす
		apBumonSelect_InitFlag = false;
	}
	apBumonSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
