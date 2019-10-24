<!-- Rev 11.6.20 KanriKubun2Select_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: KanriKubun2Select_js.asp
'*	機能概要		: 管理区分セレクト(企業識別なし版)共通Javascript処理
'*	備考			: 
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'************************************************************************


Sub csIncludeKanriKubun2SelectHeader()
'************************************************************************
'*	関数名			: Sub csIncludeKanriKubun2SelectHeader
'*	機能概要		: 管理区分セレクトボックス(企業識別なし版)用のHTMLヘッダ内インクルード文を作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.3.12 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agKanriKubun2Select_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agKanriKubun2Select_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agKanriKubun2Select_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agKanriKubun2Select_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agKanriKubun2Select_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agKanriKubun2Select_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agKanriKubun2Select_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agKanriKubun2Select_FormId       = "";           // 所属フォーム名

var agKanriKubun2Select_CoupledFlag  = false;        // 連動フラグ
var agKanriKubun2Select_InitFlag     = true;         // 初期表示フラグ
var agKanriKubun2Select_DisabledFlag = false;        // 不活性フラグ
var agKanriKubun2Select_LoadFlag     = false;        // ロード中フラグ

var agKanriKubun2Select1_InitValue    = "0";         // 初期選択店舗ｲﾝﾃﾞｯｸｽ1
var agKanriKubun2Select1_FlagNoSelect = "1";         // 選択無し表示ﾌﾗｸﾞ1(0:表示しない 1:表示する)
var agKanriKubun2Select1_InitFlag     = true;        // 初期表示フラグ1
var agKanriKubun2Select1_DisabledFlag = false;       // 不活性フラグ1
var agKanriKubun2Select1_LoadFlag     = false;       // ロード中フラグ1

var agKanriKubun2Select2_InitValue    = "0";         // 初期選択店舗ｲﾝﾃﾞｯｸｽ2
var agKanriKubun2Select2_FlagNoSelect = "1";         // 選択無し表示ﾌﾗｸﾞ2(0:表示しない 1:表示する)
var agKanriKubun2Select2_InitFlag     = true;        // 初期表示フラグ2
var agKanriKubun2Select2_DisabledFlag = false;       // 不活性フラグ2
var agKanriKubun2Select2_LoadFlag     = false;       // ロード中フラグ2

var agKanriKubun2Select3_InitValue    = "0";         // 初期選択店舗ｲﾝﾃﾞｯｸｽ3
var agKanriKubun2Select3_FlagNoSelect = "1";         // 選択無し表示ﾌﾗｸﾞ3(0:表示しない 1:表示する)
var agKanriKubun2Select3_InitFlag     = true;        // 初期表示フラグ3
var agKanriKubun2Select3_DisabledFlag = false;       // 不活性フラグ3
var agKanriKubun2Select3_LoadFlag     = false;       // ロード中フラグ3

$(function(){

	// 指定値を取得
	if ($("#idKanriKubun2Selector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agKanriKubun2Select_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agKanriKubun2Select_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agKanriKubun2Select_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agKanriKubun2Select_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agKanriKubun2Select_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agKanriKubun2Select_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_KanriKubun2_InitValue").size()     != 0) {agKanriKubun2Select_InitValue     = $("#idSelect_KanriKubun2_InitValue").val();}
		if ($("#idSelect_KanriKubun2_FlagNoSelect").size()  != 0) {agKanriKubun2Select_FlagNoSelect  = $("#idSelect_KanriKubun2_FlagNoSelect").val();}
		if ($("#idSelect_KanriKubun2_InitValue1").size()    != 0) {agKanriKubun2Select1_InitValue    = $("#idSelect_KanriKubun2_InitValue1").val();}
		if ($("#idSelect_KanriKubun2_FlagNoSelect1").size() != 0) {agKanriKubun2Select1_FlagNoSelect = $("#idSelect_KanriKubun2_FlagNoSelect1").val();}
		if ($("#idSelect_KanriKubun2_InitValue2").size()    != 0) {agKanriKubun2Select2_InitValue    = $("#idSelect_KanriKubun2_InitValue2").val();}
		if ($("#idSelect_KanriKubun2_FlagNoSelect2").size() != 0) {agKanriKubun2Select2_FlagNoSelect = $("#idSelect_KanriKubun2_FlagNoSelect2").val();}
		if ($("#idSelect_KanriKubun2_InitValue3").size()    != 0) {agKanriKubun2Select3_InitValue    = $("#idSelect_KanriKubun2_InitValue3").val();}
		if ($("#idSelect_KanriKubun2_FlagNoSelect3").size() != 0) {agKanriKubun2Select3_FlagNoSelect = $("#idSelect_KanriKubun2_FlagNoSelect3").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agKanriKubun2Select_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadKanriKubun2Select();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadKanriKubun2Select();
	}
    
    // 所属フォームリセット時処理
    if (agKanriKubun2Select_FormId != "") {
		if (agKanriKubun2Select_CoupledFlag == true) {
			$("#" + agKanriKubun2Select_FormId).bind("reset", function() {
				agKanriKubun2Select_InitFlag = true
				agKanriKubun2Select1_InitFlag = true
				agKanriKubun2Select2_InitFlag = true
				agKanriKubun2Select3_InitValue = true
			})
		} else {
			$("#" + agKanriKubun2Select_FormId).bind("reset", function() {
				agKanriKubun2Select_InitFlag = true
				agKanriKubun2Select1_InitFlag = true
				agKanriKubun2Select2_InitFlag = true
				agKanriKubun2Select3_InitFlag = true
				cfLoadKanriKubun2Select();
			})
		}
	}
    
})

// 管理区分セレクトの再読込み
function cfLoadKanriKubun2Select() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idKanriKubun2Selector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agKanriKubun2Select_LoadFlag == true) { return; }
	if (agKanriKubun2Select1_LoadFlag == true) { return; }
	if (agKanriKubun2Select2_LoadFlag == true) { return; }
	if (agKanriKubun2Select3_LoadFlag == true) { return; }
	agKanriKubun2Select_LoadFlag = true;
	
	// 管理区分セレクト無効化
	agKanriKubun2Select_DisabledFlag = $("#idKanriKubun2Selector").attr("disabled");
	$("#idKanriKubun2Selector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agKanriKubun2Select_InitFlag == true) { xInitVal = agKanriKubun2Select_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idKanriKubun2Selector").load
		(  "../../common_t/selectbox/kanrikubun2/KanriKubun2Select_ajax.asp"
		 , {  hidMode         : agKanriKubun2Select_Mode
			, hidLogonKigyoCd : agKanriKubun2Select_LogonKigyoCd
			, hidLogonId      : agKanriKubun2Select_LogonUserId
			, hidKintnDay     : agKanriKubun2Select_KitenDay
			, hidTenpoKbn     : agKanriKubun2Select_TenpoKbn
			, hidInitSelected : xInitVal
			, hidFlagNoSelect : agKanriKubun2Select_FlagNoSelect
			, hidSelKigyoCd   : xSelKigyoCd
		   }
		 , function(text, status) {cfLoadKanriKubun2Select_CallBack(text, status);}
		);
	if(0 < $("#idKanriKubun2Selector1").size() && cfIsSelectBox("idKanriKubun2Selector1")){
		agKanriKubun2Select1_LoadFlag = true;
		// 管理区分セレクト無効化
		agKanriKubun2Select1_DisabledFlag = $("#idKanriKubun2Selector1").attr("disabled");
		$("#idKanriKubun2Selector1").attr("disabled", "disabled");
		// 初期値取得
		if (agKanriKubun2Select1_InitFlag == true) { xInitVal = agKanriKubun2Select1_InitValue; }
		$("#idKanriKubun2Selector1").load
			(  "../../common_t/selectbox/kanrikubun2/KanriKubun2Select_ajax.asp"
			 , {  hidMode         : agKanriKubun2Select_Mode
				, hidLogonKigyoCd : agKanriKubun2Select_LogonKigyoCd
				, hidLogonId      : agKanriKubun2Select_LogonUserId
				, hidKintnDay     : agKanriKubun2Select_KitenDay
				, hidTenpoKbn     : agKanriKubun2Select_TenpoKbn
				, hidInitSelected : xInitVal
				, hidFlagNoSelect : agKanriKubun2Select1_FlagNoSelect
				, hidSelKigyoCd   : xSelKigyoCd
			   }
			 , function(text, status) {cfLoadKanriKubun2Select1_CallBack(text, status);}
			);
	}
	if(0 < $("#idKanriKubun2Selector2").size() && cfIsSelectBox("idKanriKubun2Selector2")){
		agKanriKubun2Select2_LoadFlag = true;
		// 管理区分セレクト無効化
		agKanriKubun2Select2_DisabledFlag = $("#idKanriKubun2Selector2").attr("disabled");
		$("#idKanriKubun2Selector2").attr("disabled", "disabled");
		// 初期値取得
		if (agKanriKubun2Select2_InitFlag == true) { xInitVal = agKanriKubun2Select2_InitValue; }
		$("#idKanriKubun2Selector2").load
			(  "../../common_t/selectbox/kanrikubun2/KanriKubun2Select_ajax.asp"
			 , {  hidMode         : agKanriKubun2Select_Mode
				, hidLogonKigyoCd : agKanriKubun2Select_LogonKigyoCd
				, hidLogonId      : agKanriKubun2Select_LogonUserId
				, hidKintnDay     : agKanriKubun2Select_KitenDay
				, hidTenpoKbn     : agKanriKubun2Select_TenpoKbn
				, hidInitSelected : xInitVal
				, hidFlagNoSelect : agKanriKubun2Select2_FlagNoSelect
				, hidSelKigyoCd   : xSelKigyoCd
			   }
			 , function(text, status) {cfLoadKanriKubun2Select2_CallBack(text, status);}
			);
	}
	if(0 < $("#idKanriKubun2Selector3").size() && cfIsSelectBox("idKanriKubun2Selector3")){
		agKanriKubun2Select3_LoadFlag = true;
		// 管理区分セレクト無効化
		agKanriKubun2Select3_DisabledFlag = $("#idKanriKubun2Selector3").attr("disabled");
		$("#idKanriKubun2Selector3").attr("disabled", "disabled");
		// 初期値取得
		if (agKanriKubun2Select3_InitFlag == true) { xInitVal = agKanriKubun2Select3_InitValue; }
		$("#idKanriKubun2Selector3").load
			(  "../../common_t/selectbox/kanrikubun2/KanriKubun2Select_ajax.asp"
			 , {  hidMode         : agKanriKubun2Select_Mode
				, hidLogonKigyoCd : agKanriKubun2Select_LogonKigyoCd
				, hidLogonId      : agKanriKubun2Select_LogonUserId
				, hidKintnDay     : agKanriKubun2Select_KitenDay
				, hidTenpoKbn     : agKanriKubun2Select_TenpoKbn
				, hidInitSelected : xInitVal
				, hidFlagNoSelect : agKanriKubun2Select3_FlagNoSelect
				, hidSelKigyoCd   : xSelKigyoCd
			   }
			 , function(text, status) {cfLoadKanriKubun2Select3_CallBack(text, status);}
			);
	}
}
// 管理区分セレクトの再読込み(コールバック)
function cfLoadKanriKubun2Select_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubun2Select_DisabledFlag == false) {
			$("#idKanriKubun2Selector").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubun2Selector").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubun2Select_InitFlag = false;
	}
	agKanriKubun2Select_LoadFlag = false;
}
// 管理区分セレクト1の再読込み(コールバック)
function cfLoadKanriKubun2Select1_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubun2Select1_DisabledFlag == false) {
			$("#idKanriKubun2Selector1").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubun2Selector1").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubun2Select1_InitFlag = false;
	}
	agKanriKubun2Select1_LoadFlag = false;
}
// 管理区分セレクト2の再読込み(コールバック)
function cfLoadKanriKubun2Select2_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubun2Select2_DisabledFlag == false) {
			$("#idKanriKubun2Selector2").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubun2Selector2").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubun2Select2_InitFlag = false;
	}
	agKanriKubun2Select2_LoadFlag = false;
}
// 管理区分セレクト3の再読込み(コールバック)
function cfLoadKanriKubun2Select3_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubun2Select3_DisabledFlag == false) {
			$("#idKanriKubun2Selector3").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubun2Selector3").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubun2Select3_InitFlag = false;
	}
	agKanriKubun2Select3_LoadFlag = false;
}
//-->
</script>
<%
End Sub
%>
